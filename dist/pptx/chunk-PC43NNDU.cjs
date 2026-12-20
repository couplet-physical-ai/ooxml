'use strict';

// src/form/picture-compression.ts
async function openRaster(source, header) {
  const bitmap = await createImageBitmap(source);
  if (!(bitmap.width === header.width && bitmap.height === header.height) && !(bitmap.width === header.height && bitmap.height === header.width)) {
    bitmap.close();
    throw new Error("Decoded raster dimensions differ from the header");
  }
  return { bitmap, source };
}
function contextFor(width, height) {
  const context = new OffscreenCanvas(width, height).getContext("2d");
  if (!context) throw new Error("Offscreen canvas is unavailable");
  return context;
}
function pictureResampleScale(pixels, { width, height, ppi, crop }) {
  const [left, top, right, bottom] = crop;
  const visibleX = Math.max(0.01, 1 - left - right);
  const visibleY = Math.max(0.01, 1 - top - bottom);
  const xScale = width * ppi / (96 * pixels.width * visibleX);
  const yScale = height * ppi / (96 * pixels.height * visibleY);
  if (!Number.isFinite(xScale) || !Number.isFinite(yScale))
    throw new Error("Invalid picture frame");
  return Math.min(1, Math.max(0, xScale, yScale));
}
async function compressRaster({ bitmap, source }, options) {
  const [left, top, right, bottom] = options.crop;
  const deletedCrop = options.deleteCrop && options.crop.every((edge) => edge >= 0) && left + right < 1 && top + bottom < 1 && options.crop.some((edge) => edge > 0);
  const x = deletedCrop ? left * bitmap.width : 0;
  const y = deletedCrop ? top * bitmap.height : 0;
  const width = deletedCrop ? (1 - left - right) * bitmap.width : bitmap.width;
  const height = deletedCrop ? (1 - top - bottom) * bitmap.height : bitmap.height;
  const scale = pictureResampleScale(bitmap, options);
  const outputWidth = Math.max(1, Math.round(width * scale));
  const outputHeight = Math.max(1, Math.round(height * scale));
  const context = contextFor(outputWidth, outputHeight);
  context.imageSmoothingQuality = "high";
  context.drawImage(bitmap, x, y, width, height, 0, 0, outputWidth, outputHeight);
  const image = await context.canvas.convertToBlob({ type: source.type, quality: 0.84 });
  return { kind: "compressed", image, deletedCrop };
}

exports.compressRaster = compressRaster;
exports.contextFor = contextFor;
exports.openRaster = openRaster;
exports.pictureResampleScale = pictureResampleScale;

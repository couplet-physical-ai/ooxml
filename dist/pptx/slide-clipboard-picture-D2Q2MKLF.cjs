'use strict';

var chunkVPL3FOZA_cjs = require('./chunk-VPL3FOZA.cjs');
var chunkOCRITRAE_cjs = require('./chunk-OCRITRAE.cjs');
require('./chunk-EUPLKPTJ.cjs');

// src/pptx/export/slide-clipboard-picture.ts
async function slideClipboardPicture(handler, slides, index) {
  const images = await handler.exportSlides(slides, {
    format: "svg",
    slideIndices: [index],
    includeHidden: true
  });
  const bytes = images.get(index);
  if (!bytes) return null;
  const svg = new TextDecoder().decode(bytes);
  const box = /^<svg\b[^>]*\bviewBox="0 0 ([^ ]+) ([^"]+)"/u.exec(svg);
  if (!box) return null;
  const w = Number(box[1]);
  const h = Number(box[2]);
  if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) return null;
  const scale = Math.min(2, 2048 / Math.max(w, h));
  const width = Math.max(1, Math.round(w * scale));
  const height = Math.max(1, Math.round(h * scale));
  const canvas = await chunkOCRITRAE_cjs.rasterizeForeignObjectSvg(chunkVPL3FOZA_cjs.embedSymbolFallbackFace(svg), width, height);
  return chunkVPL3FOZA_cjs.rasterResultToPngBlob({ kind: "canvas", canvas, strategy: "vectorSvg", width, height });
}

exports.slideClipboardPicture = slideClipboardPicture;

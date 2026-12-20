import { embedSymbolFallbackFace, rasterResultToPngBlob } from './chunk-STHIUO2J.mjs';
import { rasterizeForeignObjectSvg } from './chunk-INTTZIPR.mjs';
import './chunk-US7QDZQE.mjs';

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
  const canvas = await rasterizeForeignObjectSvg(embedSymbolFallbackFace(svg), width, height);
  return rasterResultToPngBlob({ kind: "canvas", canvas, strategy: "vectorSvg", width, height });
}

export { slideClipboardPicture };

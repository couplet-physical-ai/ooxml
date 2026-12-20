import { releaseCanvas } from './chunk-INTTZIPR.mjs';
import { SYMBOL_FALLBACK_CSS } from './chunk-US7QDZQE.mjs';
import { SYMBOL_FALLBACK_FAMILY } from 'ooxml-core/text';

// src/pptx/export/raster-result-to-blob.ts
async function rasterResultToPngBlob(result) {
  if (result.kind === "png-bytes") {
    return new Blob([result.bytes.slice()], { type: "image/png" });
  }
  const canvas = result.canvas;
  return new Promise((resolve, reject) => {
    try {
      canvas.toBlob((blob) => {
        releaseCanvas(canvas);
        if (blob) resolve(blob);
        else reject(new Error("Canvas toBlob returned null"));
      }, "image/png");
    } catch (error) {
      releaseCanvas(canvas);
      reject(error);
    }
  });
}
async function rasterResultToPngDataUrl(result) {
  if (result.kind === "canvas") {
    const url = result.canvas.toDataURL("image/png");
    releaseCanvas(result.canvas);
    return url;
  }
  const blob = await rasterResultToPngBlob(result);
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}
function embedSymbolFallbackFace(svg) {
  if (!svg.includes(SYMBOL_FALLBACK_FAMILY) || svg.includes(`font-family: "${SYMBOL_FALLBACK_FAMILY}"`)) {
    return svg;
  }
  const open = svg.indexOf(">");
  return open < 0 ? svg : `${svg.slice(0, open + 1)}<defs><style>${SYMBOL_FALLBACK_CSS}</style></defs>${svg.slice(open + 1)}`;
}
function svgFileBlob(svg, options) {
  return new Blob([options?.embedSymbolFallback === false ? svg : embedSymbolFallbackFace(svg)], {
    type: "image/svg+xml;charset=utf-8"
  });
}

export { embedSymbolFallbackFace, rasterResultToPngBlob, rasterResultToPngDataUrl, svgFileBlob };

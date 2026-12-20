'use strict';

var chunkOUZ46KJO_cjs = require('./chunk-OUZ46KJO.cjs');
var chunkOCRITRAE_cjs = require('./chunk-OCRITRAE.cjs');
var write = require('ooxml-core/pdf/write');

var PDF_PICTURE_CODES = [
  "filterAsPicture",
  "blendAsPicture",
  "threeDAsPicture",
  "mediaAsPicture",
  "textShadowAsPicture",
  "svgAsPicture",
  "fillTextAsPicture",
  "boxFillAsPicture",
  "borderAsPicture",
  "shadowAsPicture",
  "verticalTextAsPicture",
  "textColourAsPicture",
  "complexScriptAsPicture",
  "noFontTextAsPicture"
];
var PDF_SLIDE_CODES = [
  "slideTooMuchText",
  "slideTooManyEffects",
  "slideNotCaptured"
];
var PDF_OMITTED_CODES = [
  "backgroundPictureMissing",
  "pictureMissing",
  "effectMissing",
  "drawingPartMissing",
  "unsearchableText"
];
var PDF_FONT_CODES = ["fontStandard", "fontSubstituted"];
var PDF_SIMPLIFIED_CODES = ["groupOpacity", ...write.PDF_SVG_NOTE_CODES];
var PDF_NOTE_CODES = ["searchableText"];
var CATEGORY = new Map([
  ...PDF_PICTURE_CODES.map((code) => [code, "picture"]),
  ...PDF_SLIDE_CODES.map((code) => [code, "slide"]),
  ...PDF_OMITTED_CODES.map((code) => [code, "omitted"]),
  ...PDF_FONT_CODES.map((code) => [code, "font"]),
  ...PDF_SIMPLIFIED_CODES.map((code) => [code, "simplified"]),
  ...PDF_NOTE_CODES.map((code) => [code, "note"])
]);
var PDF_EXPORT_DIAGNOSTIC_CODES = [...CATEGORY.keys()];
function pdfDiagnosticCategory(code) {
  return CATEGORY.get(code) ?? "note";
}
function pdfDiagnosticMessageKey(code) {
  return `pptx.pdfExport.diagnostic.${code}`;
}
var identity = (diagnostic) => diagnostic.params ? `${diagnostic.code}|${Object.entries(diagnostic.params).sort(([a], [b]) => a.localeCompare(b)).map(([key, value]) => `${key}=${value}`).join("|")}` : diagnostic.code;
var PdfDiagnosticSet = class {
  #items = /* @__PURE__ */ new Map();
  add(code, params) {
    const diagnostic = params ? { code, params } : { code };
    const key = identity(diagnostic);
    if (!this.#items.has(key)) this.#items.set(key, diagnostic);
  }
  addAll(diagnostics) {
    for (const diagnostic of diagnostics) this.add(diagnostic.code, diagnostic.params);
  }
  get size() {
    return this.#items.size;
  }
  toArray() {
    return [...this.#items.values()];
  }
};
function distinctPdfDiagnostics(diagnostics) {
  const set = new PdfDiagnosticSet();
  set.addAll(diagnostics);
  return set.toArray();
}

// src/pptx/export/canvas-size-probe.ts
var CANVAS_DIMENSION_CANDIDATES = [
  16384,
  14188,
  11180,
  8192,
  4096,
  2048
];
var MARKER = { r: 17, g: 187, b: 221, a: 255 };
function canvasReportsMarker(factory, dim) {
  try {
    const canvas = factory(dim, 1);
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      return { ok: false, probeFailed: true };
    }
    ctx.fillStyle = `rgba(${MARKER.r},${MARKER.g},${MARKER.b},1)`;
    ctx.fillRect(dim - 1, 0, 1, 1);
    const pixel = ctx.getImageData(dim - 1, 0, 1, 1).data;
    const ok = pixel[0] === MARKER.r && pixel[1] === MARKER.g && pixel[2] === MARKER.b;
    canvas.width = 0;
    canvas.height = 0;
    return { ok, probeFailed: false };
  } catch {
    return { ok: false, probeFailed: false };
  }
}
function probeMaxCanvasDimension(factory = (w, h) => {
  const el = document.createElement("canvas");
  el.width = w;
  el.height = h;
  return el;
}) {
  for (const dim of CANVAS_DIMENSION_CANDIDATES) {
    const { ok, probeFailed } = canvasReportsMarker(factory, dim);
    if (ok) {
      return dim;
    }
    if (probeFailed) {
      break;
    }
  }
  return CANVAS_DIMENSION_CANDIDATES[CANVAS_DIMENSION_CANDIDATES.length - 1];
}
var cachedMaxDim;
function getMaxCanvasDimension(factory) {
  if (cachedMaxDim === void 0) {
    cachedMaxDim = probeMaxCanvasDimension(factory);
  }
  return cachedMaxDim;
}
function _resetCanvasDimensionCache() {
  cachedMaxDim = void 0;
}

// src/pptx/export/rasterize-element-strategy.ts
function ensureExactSize(canvas, outputSize) {
  if (canvas.width === outputSize.width && canvas.height === outputSize.height) {
    return canvas;
  }
  const exact = document.createElement("canvas");
  exact.width = outputSize.width;
  exact.height = outputSize.height;
  const ctx = exact.getContext("2d");
  if (!ctx) {
    return canvas;
  }
  ctx.drawImage(
    canvas,
    0,
    0,
    canvas.width,
    canvas.height,
    0,
    0,
    outputSize.width,
    outputSize.height
  );
  return exact;
}
async function rasterizeWindow(body, sourceRect, outputSize, backgroundColor, options) {
  const { mode = "auto", vectorSvgFallback, html2canvasFallback, onStrategyFailed } = options;
  if (mode !== "html2canvas" && body && body.allEmbedded) {
    try {
      const svg = chunkOUZ46KJO_cjs.wrapForeignObjectSvg(body.bodyMarkup, {
        viewBoxX: sourceRect.x,
        viewBoxY: sourceRect.y,
        viewBoxWidth: sourceRect.width,
        viewBoxHeight: sourceRect.height,
        outputWidth: outputSize.width,
        outputHeight: outputSize.height
      });
      const canvas2 = await chunkOCRITRAE_cjs.rasterizeForeignObjectSvg(
        svg,
        outputSize.width,
        outputSize.height,
        backgroundColor
      );
      return { canvas: ensureExactSize(canvas2, outputSize), strategy: "foreignObject" };
    } catch (error) {
      onStrategyFailed?.(
        "foreignObject",
        error instanceof chunkOCRITRAE_cjs.ForeignObjectRasterError ? error : error
      );
    }
  }
  if (mode !== "html2canvas" && vectorSvgFallback) {
    try {
      const canvas2 = await vectorSvgFallback(sourceRect, outputSize);
      return { canvas: ensureExactSize(canvas2, outputSize), strategy: "vectorSvg" };
    } catch (error) {
      onStrategyFailed?.("vectorSvg", error);
    }
  }
  const canvas = await html2canvasFallback(sourceRect, outputSize);
  return { canvas: ensureExactSize(canvas, outputSize), strategy: "html2canvas" };
}

exports.CANVAS_DIMENSION_CANDIDATES = CANVAS_DIMENSION_CANDIDATES;
exports.PDF_EXPORT_DIAGNOSTIC_CODES = PDF_EXPORT_DIAGNOSTIC_CODES;
exports.PDF_FONT_CODES = PDF_FONT_CODES;
exports.PDF_NOTE_CODES = PDF_NOTE_CODES;
exports.PDF_OMITTED_CODES = PDF_OMITTED_CODES;
exports.PDF_PICTURE_CODES = PDF_PICTURE_CODES;
exports.PDF_SIMPLIFIED_CODES = PDF_SIMPLIFIED_CODES;
exports.PDF_SLIDE_CODES = PDF_SLIDE_CODES;
exports.PdfDiagnosticSet = PdfDiagnosticSet;
exports._resetCanvasDimensionCache = _resetCanvasDimensionCache;
exports.distinctPdfDiagnostics = distinctPdfDiagnostics;
exports.getMaxCanvasDimension = getMaxCanvasDimension;
exports.pdfDiagnosticCategory = pdfDiagnosticCategory;
exports.pdfDiagnosticMessageKey = pdfDiagnosticMessageKey;
exports.probeMaxCanvasDimension = probeMaxCanvasDimension;
exports.rasterizeWindow = rasterizeWindow;

'use strict';

// src/pptx/render/webkit-engine.ts
function isIosWebKit(env) {
  const userAgent = env?.userAgent ?? "";
  if (/iPad|iPhone|iPod/.test(userAgent)) return true;
  return /Macintosh/.test(userAgent) && (env?.maxTouchPoints ?? 0) > 1;
}
function isWebKitEngine(env) {
  if (isIosWebKit(env)) return true;
  const userAgent = env?.userAgent ?? "";
  return /AppleWebKit/.test(userAgent) && /Safari\//.test(userAgent) && !/Chrome|Chromium|Edg\/|Android/.test(userAgent);
}
function currentWebKitEnvironment() {
  return typeof navigator === "undefined" ? void 0 : navigator;
}

// src/pptx/export/rasterize-foreign-object.ts
var ForeignObjectRasterError = class extends Error {
  constructor(message, cause) {
    super(message);
    this.cause = cause;
    this.name = "ForeignObjectRasterError";
  }
  cause;
};
async function loadImage(src) {
  const img = await new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve(image);
    image.onerror = (event) => reject(new ForeignObjectRasterError("SVG image failed to load", event));
    image.src = src;
  });
  if (typeof img.decode === "function") await img.decode().catch(() => void 0);
  return img;
}
function nextFrame() {
  return new Promise((resolve) => {
    if (typeof requestAnimationFrame === "function") requestAnimationFrame(() => resolve());
    else setTimeout(resolve, 16);
  });
}
var FOREIGN_OBJECT_SVG_DATA_URL_PREFIX = "data:image/svg+xml;charset=utf-8,";
function foreignObjectSvgToDataUrl(svg) {
  return `${FOREIGN_OBJECT_SVG_DATA_URL_PREFIX}${encodeURIComponent(svg)}`;
}
async function rasterizeForeignObjectSvg(svg, outputWidth, outputHeight, backgroundColor, options = {}) {
  const img = await loadImage(foreignObjectSvgToDataUrl(svg));
  const canvas = document.createElement("canvas");
  canvas.width = outputWidth;
  canvas.height = outputHeight;
  const ctx = canvas.getContext("2d");
  if (!ctx) {
    throw new ForeignObjectRasterError("2D canvas context unavailable");
  }
  const draw = () => {
    ctx.clearRect(0, 0, outputWidth, outputHeight);
    if (backgroundColor) {
      ctx.fillStyle = backgroundColor;
      ctx.fillRect(0, 0, outputWidth, outputHeight);
    }
    ctx.drawImage(img, 0, 0, outputWidth, outputHeight);
  };
  draw();
  if (options.redrawAfterFrame ?? isWebKitEngine(currentWebKitEnvironment())) {
    await (options.nextFrame ?? nextFrame)();
    draw();
  }
  try {
    ctx.getImageData(0, 0, 1, 1);
  } catch (cause) {
    throw new ForeignObjectRasterError(
      "Canvas tainted by an un-embedded cross-origin resource",
      cause
    );
  }
  return canvas;
}

// src/pptx/render/canvas-area-cap.ts
var IOS_CANVAS_MAX_AREA = 16777216;
function maxCanvasAreaFor(maxDim, env = globalThis.navigator) {
  const square = Math.max(1, Math.floor(maxDim)) ** 2;
  return isIosWebKit(env) ? Math.min(square, IOS_CANVAS_MAX_AREA) : square;
}
function releaseCanvas(canvas) {
  if (!canvas) return;
  try {
    canvas.width = 0;
    canvas.height = 0;
  } catch {
  }
}

exports.FOREIGN_OBJECT_SVG_DATA_URL_PREFIX = FOREIGN_OBJECT_SVG_DATA_URL_PREFIX;
exports.ForeignObjectRasterError = ForeignObjectRasterError;
exports.IOS_CANVAS_MAX_AREA = IOS_CANVAS_MAX_AREA;
exports.currentWebKitEnvironment = currentWebKitEnvironment;
exports.foreignObjectSvgToDataUrl = foreignObjectSvgToDataUrl;
exports.isIosWebKit = isIosWebKit;
exports.maxCanvasAreaFor = maxCanvasAreaFor;
exports.rasterizeForeignObjectSvg = rasterizeForeignObjectSvg;
exports.releaseCanvas = releaseCanvas;

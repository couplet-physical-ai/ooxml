'use strict';

var chunkKCPJIUXR_cjs = require('./chunk-KCPJIUXR.cjs');
var chunkHJ3JZXOL_cjs = require('./chunk-HJ3JZXOL.cjs');

// src/pptx/export/css-preprocessing-flatten.ts
function parseBlurValue(filter) {
  const match = filter.match(/blur\(\s*([\d.]+)\s*px\s*\)/i);
  return match ? parseFloat(match[1]) : 0;
}
function flattenBackdropFilter(root) {
  const elements = root.querySelectorAll("*");
  const view = root.ownerDocument?.defaultView ?? window;
  const flatten = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = view.getComputedStyle(htmlEl);
    const backdropFilter = computed.getPropertyValue("backdrop-filter") || computed.getPropertyValue("-webkit-backdrop-filter");
    if (!backdropFilter || backdropFilter === "none") {
      return;
    }
    const blurPx = parseBlurValue(backdropFilter);
    htmlEl.style.setProperty("backdrop-filter", "none");
    htmlEl.style.setProperty("-webkit-backdrop-filter", "none");
    if (blurPx > 0) {
      const currentBg = computed.getPropertyValue("background-color");
      if (!currentBg || currentBg === "transparent" || currentBg === "rgba(0, 0, 0, 0)") {
        const opacity = Math.min(0.85, 0.4 + blurPx * 0.02);
        htmlEl.style.setProperty("background-color", `rgba(255, 255, 255, ${opacity.toFixed(2)})`);
      }
    }
  };
  flatten(root);
  elements.forEach(flatten);
}
var BLEND_MODE_OPACITY_MAP = {
  multiply: 0.85,
  screen: 0.9,
  overlay: 0.8,
  darken: 0.9,
  lighten: 0.9,
  "color-dodge": 0.85,
  "color-burn": 0.85,
  "hard-light": 0.8,
  "soft-light": 0.9,
  difference: 0.7,
  exclusion: 0.75,
  hue: 0.85,
  saturation: 0.85,
  color: 0.85,
  luminosity: 0.85
};
function flattenMixBlendMode(root) {
  const elements = root.querySelectorAll("*");
  const view = root.ownerDocument?.defaultView ?? window;
  const flatten = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = view.getComputedStyle(htmlEl);
    const blendMode = computed.getPropertyValue("mix-blend-mode");
    if (!blendMode || blendMode === "normal") {
      return;
    }
    htmlEl.style.setProperty("mix-blend-mode", "normal");
    const currentOpacity = parseFloat(computed.getPropertyValue("opacity") || "1");
    const blendOpacity = BLEND_MODE_OPACITY_MAP[blendMode] ?? 1;
    const combinedOpacity = currentOpacity * blendOpacity;
    if (combinedOpacity < 1) {
      htmlEl.style.setProperty("opacity", combinedOpacity.toFixed(2));
    }
  };
  flatten(root);
  elements.forEach(flatten);
}
var TRANSFORM_3D_RE = /(?:translate3d|rotate3d|scale3d|matrix3d|perspective|translateZ|rotateX|rotateY|scaleZ)\s*\(/gi;
function has3dTransform(transformValue) {
  if (!transformValue || transformValue === "none") {
    return false;
  }
  const re = /(?:translate3d|rotate3d|scale3d|matrix3d|perspective|translateZ|rotateX|rotateY|scaleZ)\s*\(/i;
  return re.test(transformValue);
}
function flatten3dTransform(transformValue) {
  if (!transformValue || transformValue === "none") {
    return transformValue;
  }
  TRANSFORM_3D_RE.lastIndex = 0;
  if (!TRANSFORM_3D_RE.test(transformValue)) {
    return transformValue;
  }
  TRANSFORM_3D_RE.lastIndex = 0;
  let result = transformValue;
  result = result.replace(
    /translate3d\(([^()]*(?:\([^()]*\)[^()]*)*)\)/gi,
    (match, args) => {
      const parts = args.split(",");
      if (parts.length < 3) {
        return match;
      }
      return `translate(${parts[0].trim()}, ${parts[1].trim()})`;
    }
  );
  result = result.replace(/translateZ\([^)]*\)/gi, "");
  result = result.replace(/scale3d\(([^()]*(?:\([^()]*\)[^()]*)*)\)/gi, (match, args) => {
    const parts = args.split(",");
    if (parts.length < 3) {
      return match;
    }
    return `scale(${parts[0].trim()}, ${parts[1].trim()})`;
  });
  result = result.replace(/scaleZ\([^)]*\)/gi, "");
  result = result.replace(/rotate[XY]\([^)]*\)/gi, "");
  result = result.replace(/rotate3d\([^)]*\)/gi, "");
  result = result.replace(/perspective\([^)]*\)/gi, "");
  result = result.replace(/matrix3d\(([^)]*)\)/gi, (_match, args) => {
    const vals = args.split(",").map((v) => parseFloat(v.trim()));
    if (vals.length === 16 && vals.every((v) => !isNaN(v))) {
      return `matrix(${vals[0]}, ${vals[1]}, ${vals[4]}, ${vals[5]}, ${vals[12]}, ${vals[13]})`;
    }
    return "";
  });
  result = result.replace(/\s{2,}/g, " ").trim();
  if (!result) {
    return "none";
  }
  if (result === "matrix(1, 0, 0, 1, 0, 0)") {
    return "none";
  }
  return result;
}
function flatten3dTransforms(root) {
  const elements = root.querySelectorAll("*");
  const view = root.ownerDocument?.defaultView ?? window;
  const flatten = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = view.getComputedStyle(htmlEl);
    const transform = computed.getPropertyValue("transform");
    if (!transform || transform === "none") {
      return;
    }
    TRANSFORM_3D_RE.lastIndex = 0;
    if (TRANSFORM_3D_RE.test(transform)) {
      TRANSFORM_3D_RE.lastIndex = 0;
      const flattened = flatten3dTransform(transform);
      htmlEl.style.setProperty("transform", flattened);
    }
  };
  flatten(root);
  elements.forEach(flatten);
}
function removeUnsupportedFeatures(root) {
  const elements = root.querySelectorAll("*");
  const view = root.ownerDocument?.defaultView ?? window;
  const clean = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = view.getComputedStyle(htmlEl);
    const maskImage = computed.getPropertyValue("mask-image") || computed.getPropertyValue("-webkit-mask-image");
    if (maskImage && maskImage !== "none") {
      if (maskImage.includes("url(") && !maskImage.includes("data:")) {
        htmlEl.style.setProperty("mask-image", "none");
        htmlEl.style.setProperty("-webkit-mask-image", "none");
      }
    }
    const textStroke = computed.getPropertyValue("-webkit-text-stroke");
    if (textStroke && textStroke !== "0px" && textStroke !== "0px rgb(0, 0, 0)") {
      const strokeMatch = textStroke.match(/([\d.]+)px\s+(.*)/);
      if (strokeMatch) {
        const width = parseFloat(strokeMatch[1]);
        const colour = strokeMatch[2] || "black";
        const offsets = [
          [width, 0],
          [-width, 0],
          [0, width],
          [0, -width]
        ];
        const shadows = offsets.map(([x, y]) => `${x}px ${y}px 0 ${colour}`).join(", ");
        const existing = computed.getPropertyValue("text-shadow");
        const combined = existing && existing !== "none" ? `${existing}, ${shadows}` : shadows;
        htmlEl.style.setProperty("text-shadow", combined);
        htmlEl.style.setProperty("-webkit-text-stroke", "0");
      }
    }
    const contain = computed.getPropertyValue("contain").trim();
    if (contain && contain !== "none" && /\s/.test(contain)) {
      const keywords = contain.split(/\s+/);
      htmlEl.style.setProperty("contain", keywords.includes("paint") ? "paint" : keywords[0]);
    }
    if (computed.getPropertyValue("will-change").includes(",")) {
      htmlEl.style.setProperty("will-change", "auto");
    }
  };
  clean(root);
  elements.forEach(clean);
}

// src/pptx/export/css-preprocessing.ts
var VAR_DEPENDENT_PROPERTIES = [
  "color",
  "background-color",
  "background",
  "background-image",
  "border-color",
  "border-top-color",
  "border-right-color",
  "border-bottom-color",
  "border-left-color",
  "outline-color",
  "box-shadow",
  "text-shadow",
  "opacity",
  "font-size",
  "line-height",
  "letter-spacing",
  "border-radius",
  "padding",
  "margin",
  "gap",
  "width",
  "height",
  "max-width",
  "max-height",
  "min-width",
  "min-height",
  "fill",
  "stroke",
  "stop-color"
];
function resolveCustomProperties(root) {
  const elements = root.querySelectorAll("*");
  const view = root.ownerDocument?.defaultView ?? window;
  const resolve = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = view.getComputedStyle(htmlEl);
    for (const prop of VAR_DEPENDENT_PROPERTIES) {
      const inlineValue = htmlEl.style.getPropertyValue(prop);
      if (inlineValue && inlineValue.includes("var(")) {
        const computedValue = computed.getPropertyValue(prop);
        if (computedValue) {
          htmlEl.style.setProperty(prop, computedValue);
        }
      }
    }
  };
  resolve(root);
  elements.forEach(resolve);
}
function preprocessCssForCapture(root, options = {}) {
  const {
    resolveCustomProperties: doResolve = true,
    flattenBackdropFilter: doFlattenBackdrop = true,
    flattenMixBlendMode: doFlattenBlend = true,
    flatten3dTransforms: doFlatten3d = true,
    removeUnsupportedFeatures: doRemoveUnsupported = true
  } = options;
  if (doResolve) {
    resolveCustomProperties(root);
  }
  if (doFlattenBackdrop) {
    flattenBackdropFilter(root);
  }
  if (doFlattenBlend) {
    flattenMixBlendMode(root);
  }
  if (doFlatten3d) {
    flatten3dTransforms(root);
  }
  if (doRemoveUnsupported) {
    removeUnsupportedFeatures(root);
  }
}

// src/pptx/export/html2canvas-clone.ts
async function prepareHtml2CanvasClone(original, doc, clonedEl) {
  await clonedStyleSheetsLoaded(original.ownerDocument, doc);
  await chunkKCPJIUXR_cjs.settleThreeViews(original);
  pinCapturedSize(original, clonedEl);
  chunkKCPJIUXR_cjs.snapshotThreeViewsIntoClone(original, clonedEl);
  chunkKCPJIUXR_cjs.prepareExportClone(clonedEl);
  await chunkHJ3JZXOL_cjs.normalizeColorsForCapture(doc, clonedEl);
  preprocessCssForCapture(clonedEl);
}
var CLONE_STYLE_SHEET_TIMEOUT_MS = 5e3;
var LINKED_STYLE_SHEETS = 'link[rel~="stylesheet"]';
async function clonedStyleSheetsLoaded(liveDocument, cloneDocument, timeoutMs = CLONE_STYLE_SHEET_TIMEOUT_MS) {
  const loaded = new Set(
    [...liveDocument.querySelectorAll(LINKED_STYLE_SHEETS)].filter((link) => link.sheet).map((link) => link.href)
  );
  const pending = [...cloneDocument.querySelectorAll(LINKED_STYLE_SHEETS)].filter(
    (link) => !link.sheet && !link.disabled && loaded.has(link.href)
  );
  if (pending.length === 0) return;
  let timer;
  const timeout = new Promise((resolve) => {
    timer = setTimeout(resolve, timeoutMs);
  });
  const settled = Promise.all(
    pending.map(
      (link) => new Promise((resolve) => {
        link.addEventListener("load", () => resolve(), { once: true });
        link.addEventListener("error", () => resolve(), { once: true });
      })
    )
  );
  try {
    await Promise.race([settled.then(() => cloneDocument.fonts?.ready), timeout]);
  } finally {
    clearTimeout(timer);
  }
}
function composedParent(node) {
  const slot = node.assignedSlot;
  if (slot) return slot;
  const parent = node.parentNode;
  return parent?.nodeType === 11 && parent.host ? parent.host : parent;
}
var STYLE_SOURCES = 'style, link[rel~="stylesheet"]';
function holdsStyleSource(node) {
  if (node.matches(STYLE_SOURCES) || node.querySelector(STYLE_SOURCES)) return true;
  return [...node.querySelectorAll("slot")].some(
    (slot) => slot.assignedElements().some((assigned) => holdsStyleSource(assigned))
  );
}
function html2canvasCaptureScope(captured, ignore) {
  const ancestors = /* @__PURE__ */ new Set();
  for (let node = composedParent(captured); node; node = composedParent(node)) {
    ancestors.add(node);
  }
  const inside = (node) => {
    for (let current = node; current; current = composedParent(current)) {
      if (current === captured) return true;
      if (ancestors.has(current)) return false;
    }
    return false;
  };
  return (node) => {
    if (ignore?.(node)) return true;
    if (ancestors.has(node) || inside(node)) return false;
    const parent = composedParent(node);
    if (parent && ancestors.has(parent)) return false;
    return !(node.closest("head") || holdsStyleSource(node));
  };
}
function pinCapturedSize(original, clonedEl) {
  const width = original.offsetWidth;
  if (width <= 0) return;
  const display = original.ownerDocument.defaultView?.getComputedStyle(original).display;
  if (display === "inline" || display === "contents") return;
  Object.assign(clonedEl.style, {
    boxSizing: "border-box",
    width: `${width}px`,
    minWidth: "0",
    maxWidth: "none"
  });
}

exports.CLONE_STYLE_SHEET_TIMEOUT_MS = CLONE_STYLE_SHEET_TIMEOUT_MS;
exports.clonedStyleSheetsLoaded = clonedStyleSheetsLoaded;
exports.flatten3dTransform = flatten3dTransform;
exports.flatten3dTransforms = flatten3dTransforms;
exports.flattenBackdropFilter = flattenBackdropFilter;
exports.flattenMixBlendMode = flattenMixBlendMode;
exports.has3dTransform = has3dTransform;
exports.html2canvasCaptureScope = html2canvasCaptureScope;
exports.parseBlurValue = parseBlurValue;
exports.pinCapturedSize = pinCapturedSize;
exports.prepareHtml2CanvasClone = prepareHtml2CanvasClone;
exports.preprocessCssForCapture = preprocessCssForCapture;
exports.removeUnsupportedFeatures = removeUnsupportedFeatures;
exports.resolveCustomProperties = resolveCustomProperties;

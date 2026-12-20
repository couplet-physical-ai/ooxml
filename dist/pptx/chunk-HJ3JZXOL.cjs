'use strict';

// src/pptx/export/canvas-color-fix.ts
function extractBlobUrl(cssValue) {
  const startIndex = cssValue.indexOf("blob:");
  if (startIndex === -1) {
    return null;
  }
  const match = /^[^"')]+/.exec(cssValue.slice(startIndex));
  return match ? match[0] : null;
}
async function blobUrlToDataUrl(blobUrl) {
  try {
    const response = await fetch(blobUrl);
    const blob = await response.blob();
    return await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}
async function convertBlobUrlsToDataUrls(root) {
  const promises = [];
  const images = root.querySelectorAll('img[src^="blob:"]');
  for (const img of images) {
    const blobUrl = img.src;
    promises.push(
      blobUrlToDataUrl(blobUrl).then((dataUrl) => {
        if (!dataUrl) {
          return void 0;
        }
        const replacement = img.ownerDocument.createElement("img");
        for (const attr of Array.from(img.attributes)) {
          if (attr.name !== "src") {
            replacement.setAttribute(attr.name, attr.value);
          }
        }
        replacement.src = dataUrl;
        replacement.style.cssText = img.style.cssText;
        img.parentNode?.replaceChild(replacement, img);
        return void 0;
      })
    );
  }
  const allElements = root.querySelectorAll("*");
  for (const el of allElements) {
    const htmlEl = el;
    const bg = htmlEl.style.backgroundImage;
    if (bg && bg.includes("blob:")) {
      const blobUrl = extractBlobUrl(bg);
      if (blobUrl) {
        promises.push(
          blobUrlToDataUrl(blobUrl).then((dataUrl) => {
            if (dataUrl) {
              htmlEl.style.backgroundImage = bg.replace(blobUrl, dataUrl);
            }
            return void 0;
          })
        );
      }
    }
  }
  const rootBg = root.style.backgroundImage;
  if (rootBg && rootBg.includes("blob:")) {
    const blobUrl = extractBlobUrl(rootBg);
    if (blobUrl) {
      promises.push(
        blobUrlToDataUrl(blobUrl).then((dataUrl) => {
          if (dataUrl) {
            root.style.backgroundImage = rootBg.replace(blobUrl, dataUrl);
          }
          return void 0;
        })
      );
    }
  }
  await Promise.all(promises);
}
var UNSUPPORTED_COLOR_RE = /oklch|oklab|lch\(|lab\(|color\(/iu;
var UNSUPPORTED_COLOR_FN_RE = /(?:oklch|oklab|lch|lab|color)\([^)]*(?:\([^)]*\)[^)]*)*\)/giu;
var _scratchCtx;
function getScratchCtx() {
  if (_scratchCtx === void 0) {
    _scratchCtx = document.createElement("canvas").getContext("2d");
  }
  return _scratchCtx;
}
function resolveColorToSrgb(value) {
  const ctx = getScratchCtx();
  if (!ctx) {
    return value;
  }
  const SENTINEL = "#020304";
  ctx.fillStyle = SENTINEL;
  ctx.fillStyle = value.trim();
  const result = ctx.fillStyle;
  return result === SENTINEL ? value : result;
}
function replaceUnsupportedColors(value) {
  if (!UNSUPPORTED_COLOR_RE.test(value)) {
    return value;
  }
  return value.replace(UNSUPPORTED_COLOR_FN_RE, (match) => resolveColorToSrgb(match));
}
var COLOR_PROPERTIES = [
  "color",
  "background-color",
  "border-top-color",
  "border-right-color",
  "border-bottom-color",
  "border-left-color",
  "outline-color",
  "text-decoration-color",
  "column-rule-color",
  "caret-color",
  "accent-color",
  "text-emphasis-color",
  "fill",
  "stroke",
  "stop-color",
  "flood-color",
  "lighting-color"
];
var COMPLEX_COLOR_PROPERTIES = [
  "box-shadow",
  "text-shadow",
  "background-image",
  "background",
  "border-image"
];
function resolveUnsupportedColours(root) {
  const elements = root.querySelectorAll("*");
  const resolve = (el) => {
    const htmlEl = el;
    if (!htmlEl.style) {
      return;
    }
    const computed = window.getComputedStyle(htmlEl);
    for (const prop of COLOR_PROPERTIES) {
      const value = computed.getPropertyValue(prop);
      if (value && UNSUPPORTED_COLOR_RE.test(value)) {
        htmlEl.style.setProperty(prop, resolveColorToSrgb(value));
      }
    }
    for (const prop of COMPLEX_COLOR_PROPERTIES) {
      const value = computed.getPropertyValue(prop);
      if (value && UNSUPPORTED_COLOR_RE.test(value)) {
        htmlEl.style.setProperty(prop, replaceUnsupportedColors(value));
      }
    }
    const inlineStyle = htmlEl.style;
    for (let i = 0; i < inlineStyle.length; i++) {
      const prop = inlineStyle[i];
      if (!prop.startsWith("--")) {
        continue;
      }
      const value = inlineStyle.getPropertyValue(prop);
      if (value && UNSUPPORTED_COLOR_RE.test(value)) {
        inlineStyle.setProperty(prop, replaceUnsupportedColors(value));
      }
    }
  };
  resolve(root);
  elements.forEach(resolve);
}
function resolveRootCustomProperties(doc) {
  const targets = [doc.documentElement, doc.body];
  for (const target of targets) {
    if (!target) {
      continue;
    }
    const inlineStyle = target.style;
    for (let i = 0; i < inlineStyle.length; i++) {
      const prop = inlineStyle[i];
      if (!prop.startsWith("--")) {
        continue;
      }
      const value = inlineStyle.getPropertyValue(prop);
      if (value && UNSUPPORTED_COLOR_RE.test(value)) {
        inlineStyle.setProperty(prop, replaceUnsupportedColors(value));
      }
    }
  }
}
function patchStylesheets(doc) {
  const styles = doc.querySelectorAll("style");
  for (const style of styles) {
    const text = style.textContent ?? "";
    if (!UNSUPPORTED_COLOR_RE.test(text)) {
      continue;
    }
    style.textContent = text.replace(UNSUPPORTED_COLOR_FN_RE, (match) => resolveColorToSrgb(match));
  }
}
async function normalizeColorsForCapture(doc, clonedEl) {
  await convertBlobUrlsToDataUrls(clonedEl);
  patchStylesheets(doc);
  resolveRootCustomProperties(doc);
  resolveUnsupportedColours(clonedEl);
}
var _testing = {
  UNSUPPORTED_COLOR_RE,
  UNSUPPORTED_COLOR_FN_RE,
  resolveColorToSrgb,
  replaceUnsupportedColors,
  resolveUnsupportedColours,
  resolveRootCustomProperties,
  patchStylesheets,
  convertBlobUrlsToDataUrls,
  blobUrlToDataUrl,
  extractBlobUrl,
  COLOR_PROPERTIES,
  COMPLEX_COLOR_PROPERTIES,
  /** Reset the lazily-cached scratch context (useful in tests). */
  resetScratchCtx() {
    _scratchCtx = void 0;
  },
  /** Override the scratch context with a mock (useful in tests). */
  setScratchCtx(ctx) {
    _scratchCtx = ctx;
  }
};

exports._testing = _testing;
exports.convertBlobUrlsToDataUrls = convertBlobUrlsToDataUrls;
exports.normalizeColorsForCapture = normalizeColorsForCapture;

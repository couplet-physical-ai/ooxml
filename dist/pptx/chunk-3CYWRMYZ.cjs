'use strict';

var chunkEW5DW5KR_cjs = require('./chunk-EW5DW5KR.cjs');
var chunkFGKPZFLL_cjs = require('./chunk-FGKPZFLL.cjs');
var chunkUPN5FFKP_cjs = require('./chunk-UPN5FFKP.cjs');
var DOMPurify = require('dompurify');
var element = require('ooxml-core/pptx/editor/render/element');

function _interopDefault (e) { return e && e.__esModule ? e : { default: e }; }

var DOMPurify__default = /*#__PURE__*/_interopDefault(DOMPurify);

function purifyFn() {
  const purify = DOMPurify__default.default;
  return typeof purify.sanitize === "function" ? purify.sanitize : void 0;
}
function sanitizeMarkupOrEmpty(markup, config) {
  const sanitize = purifyFn();
  return sanitize ? sanitize(markup, config) : "";
}

// src/pptx/export/handout-chrome-html.ts
function handoutBackgroundStyle(chrome) {
  const bg = chrome.background;
  if (!bg) {
    return "";
  }
  const declarations = [];
  if (bg.color) {
    declarations.push(`background-color: ${chunkUPN5FFKP_cjs.escapeHtml(bg.color)};`);
  }
  if (bg.imageDataUrl) {
    declarations.push(
      `background-image: url(${chunkUPN5FFKP_cjs.safeDataImageSrc(bg.imageDataUrl)}); background-size: cover; background-position: center;`
    );
  }
  return declarations.join(" ");
}
function positionedBoxStyle(rect) {
  return `left: ${(rect.x * 100).toFixed(3)}%; top: ${(rect.y * 100).toFixed(3)}%; width: ${(rect.w * 100).toFixed(3)}%; height: ${(rect.h * 100).toFixed(3)}%;`;
}
function handoutChromeBoxesHtml(chrome) {
  const boxes = [];
  if (chrome.header) {
    boxes.push(
      `<div class="handout-chrome-box handout-chrome-box--header" style="${positionedBoxStyle(chrome.header.rect)}">${chunkUPN5FFKP_cjs.escapeHtml(chrome.header.text)}</div>`
    );
  }
  if (chrome.footer) {
    boxes.push(
      `<div class="handout-chrome-box handout-chrome-box--footer" style="${positionedBoxStyle(chrome.footer.rect)}">${chunkUPN5FFKP_cjs.escapeHtml(chrome.footer.text)}</div>`
    );
  }
  if (chrome.date) {
    boxes.push(
      `<div class="handout-chrome-box handout-chrome-box--date" style="${positionedBoxStyle(chrome.date.rect)}">${chunkUPN5FFKP_cjs.escapeHtml(chrome.date.text)}</div>`
    );
  }
  if (chrome.pageNumber) {
    boxes.push(
      `<div class="handout-chrome-box handout-chrome-box--page-number" style="${positionedBoxStyle(chrome.pageNumber.rect)}">${chunkUPN5FFKP_cjs.escapeHtml(chrome.pageNumber.text)}</div>`
    );
  }
  return boxes.join("");
}
function handoutSlideRectCellsHtml(pageImages, slideRects, slideIndices, pageStartIndex) {
  return slideRects.map((rect, cellIndex) => {
    const img = pageImages[cellIndex];
    const style = positionedBoxStyle(rect);
    const inner = img ? `<img src="${chunkUPN5FFKP_cjs.safeDataImageSrc(img)}" alt="Slide ${(slideIndices[pageStartIndex + cellIndex] ?? pageStartIndex + cellIndex) + 1}" />` : "";
    return `<div class="handout-cell handout-cell--positioned" style="${style}">${inner}</div>`;
  }).join("");
}
function hasHandoutChrome(chrome) {
  return Boolean(
    chrome.background || chrome.header || chrome.footer || chrome.date || chrome.pageNumber
  );
}

// src/pptx/export/print-document.ts
var DEFAULT_PRINT_SETTINGS = {
  printWhat: "slides",
  orientation: "landscape",
  colorMode: "color",
  frameSlides: false,
  slidesPerPage: 6,
  slideRange: "all",
  customRangeFrom: 1,
  customRangeTo: 1,
  scaleToFit: true
};
var NOTE_LINE_COUNT = 8;
function normalizeSlidesPerPage(value) {
  if (value !== void 0 && chunkEW5DW5KR_cjs.HANDOUT_OPTIONS.includes(value)) {
    return value;
  }
  return 6;
}
function validatePrintSettings(partial, slideCount) {
  const merged = { ...DEFAULT_PRINT_SETTINGS, ...partial };
  const total = Math.max(0, Math.floor(slideCount));
  const slidesPerPage = normalizeSlidesPerPage(merged.slidesPerPage);
  const orientation = effectiveOrientation(merged.printWhat, merged.orientation);
  const maxIndex = Math.max(1, total);
  let from = Math.max(1, Math.min(Math.floor(merged.customRangeFrom) || 1, maxIndex));
  let to = Math.max(1, Math.min(Math.floor(merged.customRangeTo) || 1, maxIndex));
  if (to < from) {
    const swap = from;
    from = to;
    to = swap;
  }
  return {
    printWhat: merged.printWhat,
    orientation,
    colorMode: merged.colorMode,
    frameSlides: merged.frameSlides,
    slidesPerPage,
    slideRange: merged.slideRange,
    customRangeFrom: from,
    customRangeTo: to,
    scaleToFit: merged.scaleToFit ?? true
  };
}
function effectiveOrientation(printWhat, orientation) {
  if (printWhat === "slides") {
    return orientation;
  }
  return "portrait";
}
function computeSlideIndices(slideRange, activeSlideIndex, slideCount, customRangeFrom, customRangeTo) {
  if (slideRange === "current") {
    return [activeSlideIndex];
  }
  if (slideRange === "custom") {
    const from = Math.max(0, customRangeFrom - 1);
    const to = Math.min(slideCount - 1, customRangeTo - 1);
    return Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i);
  }
  return Array.from({ length: slideCount }, (_, i) => i);
}
function filterHiddenSlideIndices(indices, slides, includeHidden) {
  if (includeHidden) {
    return indices;
  }
  return indices.filter((index) => !slides[index]?.hidden);
}
function computeSlideCount(slideRange, slideCount, customRangeFrom, customRangeTo) {
  if (slideRange === "all") {
    return slideCount;
  }
  if (slideRange === "current") {
    return 1;
  }
  const from = Math.max(1, Math.min(customRangeFrom, slideCount));
  const to = Math.max(from, Math.min(customRangeTo, slideCount));
  return to - from + 1;
}
function computeColorFilter(colorMode) {
  if (colorMode === "grayscale") {
    return "filter: grayscale(1);";
  }
  if (colorMode === "blackAndWhite") {
    return "filter: grayscale(1) contrast(2);";
  }
  return "";
}
function computePrintPageCount(slideCount, slidesPerPage) {
  if (slideCount <= 0) {
    return 0;
  }
  return Math.ceil(slideCount / slidesPerPage);
}
function estimatePageCount(printWhat, slideCount, slidesPerPage) {
  if (printWhat === "slides" || printWhat === "notes") {
    return slideCount;
  }
  if (printWhat === "outline") {
    return slideCount > 0 ? 1 : 0;
  }
  return computePrintPageCount(slideCount, slidesPerPage);
}
function slideTitle(slide, index) {
  const fallback = `Slide ${index + 1}`;
  if (!slide) {
    return fallback;
  }
  const elements = slide.elements ?? [];
  for (const el of elements) {
    if (element.isTemplateElement(el)) {
      continue;
    }
    if ("text" in el) {
      const text = el.text;
      if (typeof text === "string" && text.trim()) {
        return text;
      }
    }
  }
  return fallback;
}
function buildOutlineHtml(slideIndices, slides) {
  return slideIndices.map((idx) => {
    const slide = slides[idx];
    if (!slide) {
      return "";
    }
    const titleText = slideTitle(slide, idx);
    const notes = (slide.notes ?? "").trim();
    return `<h2>${chunkUPN5FFKP_cjs.escapeHtml(titleText)}</h2>${notes ? `<p>${chunkUPN5FFKP_cjs.escapeHtml(notes)}</p>` : ""}`;
  }).join("");
}
function buildSlidesHtml(slideImages, slideIndices) {
  return slideImages.map(
    (img, i) => `<section class="page slide-page"><img class="slide-img" src="${chunkUPN5FFKP_cjs.safeDataImageSrc(img)}" alt="Slide ${(slideIndices[i] ?? i) + 1}" /></section>`
  ).join("");
}
function buildNotesHtml(slideImages, slideIndices, slides) {
  return slideImages.map((img, i) => {
    const idx = slideIndices[i] ?? i;
    const notes = (slides[idx]?.notes ?? "").trim();
    return `<section class="page notes-page">
  <img class="notes-slide" src="${chunkUPN5FFKP_cjs.safeDataImageSrc(img)}" alt="Slide ${idx + 1}" />
  <div class="notes-text">${chunkUPN5FFKP_cjs.escapeHtml(notes)}</div>
</section>`;
  }).join("");
}
function buildNoteLines() {
  const count = NOTE_LINE_COUNT;
  const lines = Array.from(
    { length: count },
    (_, i) => `<div class="handout-note-line" style="top: ${(i + 1) / (count + 1) * 100}%"></div>`
  ).join("");
  return `<div class="handout-note-lines">${lines}</div>`;
}
function buildHandoutsHtml(slideImages, slideIndices, slidesPerPage, handoutMaster) {
  const grid = chunkEW5DW5KR_cjs.getHandoutGrid(slidesPerPage);
  const isThreePerPage = slidesPerPage === 3;
  const pages = [];
  const pageCount = computePrintPageCount(slideImages.length, slidesPerPage);
  for (let i = 0, pageIndex = 0; i < slideImages.length; i += slidesPerPage, pageIndex++) {
    const pageImgs = slideImages.slice(i, i + slidesPerPage);
    const chrome = chunkFGKPZFLL_cjs.handoutMasterChrome(handoutMaster, { pageIndex, pageCount });
    const backgroundStyle = handoutBackgroundStyle(chrome);
    const chromeBoxesHtml = handoutChromeBoxesHtml(chrome);
    const sectionStyle = backgroundStyle ? ` style="${backgroundStyle}"` : "";
    if (isThreePerPage) {
      const rows = Array.from({ length: slidesPerPage }, (_, cellIndex) => {
        const img = pageImgs[cellIndex];
        const slideCell = img ? `<div class="handout-cell"><img src="${chunkUPN5FFKP_cjs.safeDataImageSrc(img)}" alt="Slide ${(slideIndices[i + cellIndex] ?? i + cellIndex) + 1}" /></div>` : `<div class="handout-cell"></div>`;
        return `<div class="handout-row-3">${slideCell}${buildNoteLines()}</div>`;
      }).join("");
      const gridHtml = `<div class="handout-grid-3">${rows}</div>`;
      const body = chromeBoxesHtml ? `<div class="handout-chrome-frame">${chromeBoxesHtml}${gridHtml}</div>` : gridHtml;
      pages.push(`<section class="page"${sectionStyle}>${body}</section>`);
    } else {
      const cellsHtml = chrome.slideRects ? handoutSlideRectCellsHtml(pageImgs, chrome.slideRects, slideIndices, i) : Array.from({ length: slidesPerPage }, (_, cellIndex) => {
        const img = pageImgs[cellIndex];
        return img ? `<div class="handout-cell"><img src="${chunkUPN5FFKP_cjs.safeDataImageSrc(img)}" alt="Slide ${(slideIndices[i + cellIndex] ?? i + cellIndex) + 1}" /></div>` : `<div class="handout-cell"></div>`;
      }).join("");
      const gridHtml = chrome.slideRects ? `<div class="handout-grid handout-grid--positioned">${cellsHtml}</div>` : `<div class="handout-grid" style="grid-template-columns: repeat(${grid.columns}, minmax(0, 1fr)); grid-template-rows: repeat(${grid.rows}, minmax(0, 1fr));">${cellsHtml}</div>`;
      const body = chromeBoxesHtml ? `<div class="handout-chrome-frame">${chromeBoxesHtml}${gridHtml}</div>` : gridHtml;
      pages.push(`<section class="page"${sectionStyle}>${body}</section>`);
    }
  }
  return pages.join("");
}
function sanitizeOrientation(value) {
  return value === "portrait" ? "portrait" : "landscape";
}
var UNSAFE_BODY_HTML_SUBSTRINGS = [
  "<script",
  "<iframe",
  "<embed",
  "<object",
  "<foreignobject",
  // eslint-disable-next-line no-script-url -- security deny-list entry: verifies the scheme is rejected, never executed.
  "javascript:"
];
var EVENT_HANDLER_ATTR_RE = /\son\w+\s*=/iu;
function isSafePrintBodyHtml(html) {
  const lower = html.toLowerCase();
  if (UNSAFE_BODY_HTML_SUBSTRINGS.some((needle) => lower.includes(needle))) {
    return false;
  }
  return !EVENT_HANDLER_ATTR_RE.test(html);
}
var PRINT_BODY_SANITIZE_CONFIG = { USE_PROFILES: { html: true } };
function buildPrintHtmlDocument(options) {
  const { title, bodyHtml, frameSlides } = options;
  const orientation = sanitizeOrientation(options.orientation);
  const colorFilter = options.colorFilter;
  const safeBodyHtml = isSafePrintBodyHtml(bodyHtml) ? sanitizeMarkupOrEmpty(bodyHtml, PRINT_BODY_SANITIZE_CONFIG) : "";
  const frameStyle = frameSlides ? "img.slide-img, .notes-slide, .handout-cell img { border: 2px solid #000 !important; }" : "";
  const scaleToFitStyle = options.scaleToFit === false ? ".slide-page img.slide-img { max-width: none; max-height: none; width: auto; height: auto; } .handout-cell img { width: auto; height: auto; max-width: none; max-height: none; object-fit: none; }" : "";
  return `<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>${chunkUPN5FFKP_cjs.escapeHtml(title)}</title>
    <style>
      :root { color-scheme: light; }
      * { box-sizing: border-box; }
      body { margin: 0; background: #ffffff; color: #111827; font: 12px/1.4 "Segoe UI", Arial, sans-serif; ${chunkUPN5FFKP_cjs.escapeHtml(colorFilter)} }
      .page { page-break-after: always; padding: 10mm; width: 100%; }
      .page:last-child { page-break-after: auto; }
      .slide-page { display: flex; align-items: center; justify-content: center; min-height: 250mm; }
      .slide-page img.slide-img { max-width: 100%; max-height: 240mm; border-radius: 4px; }
      .notes-page { display: grid; grid-template-rows: auto 1fr; gap: 4mm; min-height: 250mm; }
      .notes-slide { width: 100%; border: 1px solid #d1d5db; border-radius: 4px; }
      .notes-text { border: 1px solid #d1d5db; border-radius: 4px; padding: 3mm; white-space: pre-wrap; }
      .handout-grid { display: grid; gap: 3mm; width: 100%; height: 250mm; }
      .handout-cell { border: 1px solid #d1d5db; border-radius: 4px; display: flex; align-items: center; justify-content: center; overflow: hidden; background: #ffffff; }
      .handout-cell img { width: 100%; height: 100%; object-fit: contain; display: block; }
      .handout-grid-3 { display: flex; flex-direction: column; gap: 4mm; width: 100%; height: 250mm; }
      .handout-row-3 { display: flex; gap: 4mm; flex: 1; }
      .handout-row-3 .handout-cell { flex: 0 0 45%; }
      .handout-note-lines { flex: 1; position: relative; border-left: 1px solid #d1d5db; padding-left: 3mm; }
      .handout-note-line { position: absolute; left: 3mm; right: 0; height: 0; border-bottom: 1px solid #d1d5db; }
      .handout-chrome-frame { position: relative; width: 100%; height: 250mm; }
      .handout-chrome-box { position: absolute; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; font-size: 8px; line-height: 1.2; color: #6b7280; display: flex; align-items: center; }
      .handout-chrome-box--header, .handout-chrome-box--date { align-items: flex-start; }
      .handout-chrome-box--footer, .handout-chrome-box--page-number { align-items: flex-end; }
      .handout-chrome-box--footer, .handout-chrome-box--page-number { justify-content: flex-start; }
      .handout-chrome-box--date, .handout-chrome-box--page-number { justify-content: flex-end; }
      .handout-grid--positioned { position: relative; height: 250mm; }
      .handout-cell--positioned { position: absolute; }
      .outline-page { padding: 10mm; }
      .outline-page h2 { font-size: 14px; margin: 12px 0 4px; color: #374151; }
      .outline-page p { font-size: 12px; margin: 2px 0 2px 16px; color: #4b5563; }
      @page { size: ${orientation}; margin: 8mm; }
      @media print {
        body {
          -webkit-print-color-adjust: exact;
          print-color-adjust: exact;
          color-adjust: exact;
        }
        * {
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
          color-adjust: exact !important;
        }
        img { break-inside: avoid; }
      }
      ${frameStyle}
      ${scaleToFitStyle}
    </style>
  </head>
  <body>${safeBodyHtml}</body>
</html>`;
}

Object.defineProperty(exports, "formatCommentTimestamp", {
  enumerable: true,
  get: function () { return element.formatCommentTimestamp; }
});
Object.defineProperty(exports, "getCommentMarkerPosition", {
  enumerable: true,
  get: function () { return element.getCommentMarkerPosition; }
});
Object.defineProperty(exports, "getConnectionSitePosition", {
  enumerable: true,
  get: function () { return element.getConnectionSitePosition; }
});
Object.defineProperty(exports, "getElementLabel", {
  enumerable: true,
  get: function () { return element.getElementLabel; }
});
Object.defineProperty(exports, "isEditableTextElement", {
  enumerable: true,
  get: function () { return element.isEditableTextElement; }
});
Object.defineProperty(exports, "isTemplateElement", {
  enumerable: true,
  get: function () { return element.isTemplateElement; }
});
Object.defineProperty(exports, "isTemplateElementId", {
  enumerable: true,
  get: function () { return element.isTemplateElementId; }
});
exports.DEFAULT_PRINT_SETTINGS = DEFAULT_PRINT_SETTINGS;
exports.buildHandoutsHtml = buildHandoutsHtml;
exports.buildNotesHtml = buildNotesHtml;
exports.buildOutlineHtml = buildOutlineHtml;
exports.buildPrintHtmlDocument = buildPrintHtmlDocument;
exports.buildSlidesHtml = buildSlidesHtml;
exports.computeColorFilter = computeColorFilter;
exports.computePrintPageCount = computePrintPageCount;
exports.computeSlideCount = computeSlideCount;
exports.computeSlideIndices = computeSlideIndices;
exports.effectiveOrientation = effectiveOrientation;
exports.estimatePageCount = estimatePageCount;
exports.filterHiddenSlideIndices = filterHiddenSlideIndices;
exports.handoutBackgroundStyle = handoutBackgroundStyle;
exports.handoutChromeBoxesHtml = handoutChromeBoxesHtml;
exports.handoutSlideRectCellsHtml = handoutSlideRectCellsHtml;
exports.hasHandoutChrome = hasHandoutChrome;
exports.normalizeSlidesPerPage = normalizeSlidesPerPage;
exports.sanitizeMarkupOrEmpty = sanitizeMarkupOrEmpty;
exports.slideTitle = slideTitle;
exports.validatePrintSettings = validatePrintSettings;

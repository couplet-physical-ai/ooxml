'use strict';

// src/pptx/render/master-page-layout.ts
var DEFAULT_MASTER_PAGE_SIZE = { width: 720, height: 960 };
var NOTES_MASTER_PLACEHOLDER_RECTS = {
  sldImg: { x: 0.1, y: 0.05, w: 0.8, h: 0.4 },
  body: { x: 0.1, y: 0.5, w: 0.8, h: 0.4 },
  hdr: { x: 0, y: 0, w: 0.4, h: 0.04 },
  ftr: { x: 0, y: 0.96, w: 0.4, h: 0.04 },
  dt: { x: 0.6, y: 0, w: 0.4, h: 0.04 },
  sldNum: { x: 0.6, y: 0.96, w: 0.4, h: 0.04 }
};
var HANDOUT_MARGIN = 0.06;
var HANDOUT_GAP = 0.02;
function computeHandoutSlotLayout(slidesPerPage, slideAspect = 4 / 3) {
  const contentW = 1 - 2 * HANDOUT_MARGIN;
  const contentH = 1 - 2 * HANDOUT_MARGIN;
  if (slidesPerPage === 1) {
    const w2 = contentW * 0.8;
    const h2 = w2 / slideAspect;
    return [
      {
        x: HANDOUT_MARGIN + (contentW - w2) / 2,
        y: HANDOUT_MARGIN + (contentH - h2) / 2,
        w: w2,
        h: h2
      }
    ];
  }
  if (slidesPerPage === 2) {
    const w2 = contentW * 0.75;
    const h2 = w2 / slideAspect;
    const startY2 = HANDOUT_MARGIN + (contentH - (h2 * 2 + HANDOUT_GAP)) / 2;
    return [0, 1].map((index) => ({
      x: HANDOUT_MARGIN + (contentW - w2) / 2,
      y: startY2 + index * (h2 + HANDOUT_GAP),
      w: w2,
      h: h2
    }));
  }
  if (slidesPerPage === 3) {
    const w2 = contentW * 0.5;
    const h2 = w2 / slideAspect;
    const startY2 = HANDOUT_MARGIN + (contentH - (h2 * 3 + HANDOUT_GAP * 2)) / 2;
    return [0, 1, 2].map((index) => ({
      x: HANDOUT_MARGIN,
      y: startY2 + index * (h2 + HANDOUT_GAP),
      w: w2,
      h: h2
    }));
  }
  const columns = slidesPerPage === 9 ? 3 : 2;
  const rows = slidesPerPage === 4 ? 2 : 3;
  if (![4, 6, 9].includes(slidesPerPage)) {
    return [];
  }
  const w = (contentW - HANDOUT_GAP * (columns - 1)) / columns;
  const h = w / slideAspect;
  const startY = HANDOUT_MARGIN + (contentH - (h * rows + HANDOUT_GAP * (rows - 1))) / 2;
  return Array.from({ length: slidesPerPage }, (_unused, index) => ({
    x: HANDOUT_MARGIN + index % columns * (w + HANDOUT_GAP),
    y: startY + Math.floor(index / columns) * (h + HANDOUT_GAP),
    w,
    h
  }));
}

// src/pptx/export/handout-master-chrome.ts
function segmentsToText(segments) {
  return segments?.map((segment) => segment.text ?? "").join("") ?? "";
}
function elementText(element) {
  const withText = element;
  return segmentsToText(withText.textSegments) || withText.text || "";
}
function elementFieldType(element) {
  const withSegments = element;
  return withSegments.textSegments?.find((segment) => segment.fieldType)?.fieldType;
}
function findPlaceholderElement(elements, placeholderType) {
  return elements?.find((element) => element.placeholderType === placeholderType);
}
var FALLBACK_LOCALE = "en-US";
function formatPrintedDate(date, locale) {
  try {
    return new Intl.DateTimeFormat(locale ?? FALLBACK_LOCALE, { dateStyle: "long" }).format(date);
  } catch {
    return date.toDateString();
  }
}
function slideRectsFromPlaceholders(placeholders) {
  if (!placeholders) {
    return void 0;
  }
  const positioned = placeholders.filter(
    (placeholder) => placeholder.type.trim().toLowerCase() === "sldimg" && placeholder.x !== void 0 && placeholder.y !== void 0 && placeholder.width !== void 0 && placeholder.height !== void 0
  ).sort((a, b) => Number(a.idx ?? 0) - Number(b.idx ?? 0));
  if (positioned.length === 0) {
    return void 0;
  }
  const { width: pageW, height: pageH } = DEFAULT_MASTER_PAGE_SIZE;
  return positioned.map((placeholder) => ({
    x: (placeholder.x ?? 0) / pageW,
    y: (placeholder.y ?? 0) / pageH,
    w: (placeholder.width ?? 0) / pageW,
    h: (placeholder.height ?? 0) / pageH
  }));
}
function handoutMasterChrome(handoutMaster, options) {
  if (!handoutMaster) {
    return {};
  }
  const chrome = {};
  if (handoutMaster.backgroundColor || handoutMaster.backgroundImage) {
    chrome.background = {
      color: handoutMaster.backgroundColor,
      imageDataUrl: handoutMaster.backgroundImage
    };
  }
  const hf = handoutMaster.headerFooter;
  const elements = handoutMaster.elements;
  const headerElement = findPlaceholderElement(elements, "hdr");
  if (hf?.hasHeader !== false && headerElement) {
    chrome.header = { text: elementText(headerElement), rect: NOTES_MASTER_PLACEHOLDER_RECTS.hdr };
  }
  const footerElement = findPlaceholderElement(elements, "ftr");
  if (hf?.hasFooter !== false && footerElement) {
    chrome.footer = { text: elementText(footerElement), rect: NOTES_MASTER_PLACEHOLDER_RECTS.ftr };
  }
  const dateElement = findPlaceholderElement(elements, "dt");
  if (hf?.hasDateTime !== false && dateElement) {
    const rawText = elementText(dateElement);
    const isAutoDate = elementFieldType(dateElement) === "datetime" || rawText.trim() === "";
    const text = isAutoDate ? formatPrintedDate(options.printedAt ?? /* @__PURE__ */ new Date(), options.locale) : rawText;
    chrome.date = { text, rect: NOTES_MASTER_PLACEHOLDER_RECTS.dt };
  }
  const pageNumberElement = findPlaceholderElement(elements, "sldnum");
  if (hf?.hasSlideNumber !== false && pageNumberElement) {
    chrome.pageNumber = {
      text: String(options.pageIndex + 1),
      rect: NOTES_MASTER_PLACEHOLDER_RECTS.sldNum
    };
  }
  const slideRects = slideRectsFromPlaceholders(handoutMaster.placeholders);
  if (slideRects) {
    chrome.slideRects = slideRects;
  }
  return chrome;
}

exports.DEFAULT_MASTER_PAGE_SIZE = DEFAULT_MASTER_PAGE_SIZE;
exports.NOTES_MASTER_PLACEHOLDER_RECTS = NOTES_MASTER_PLACEHOLDER_RECTS;
exports.computeHandoutSlotLayout = computeHandoutSlotLayout;
exports.handoutMasterChrome = handoutMasterChrome;

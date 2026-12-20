'use strict';

var chunkIFTSGHU2_cjs = require('./chunk-IFTSGHU2.cjs');
var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var chunkKCPJIUXR_cjs = require('./chunk-KCPJIUXR.cjs');
var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');
var pptx = require('ooxml-core/pptx');
var ui = require('ooxml-core/pptx/ui');
var text = require('ooxml-core/text');

// src/pptx/render/host-font-face-css.ts
var host = /* @__PURE__ */ new Set();
var embedded = /* @__PURE__ */ new Set();
var register = (sources, source) => {
  sources.add(source);
  return () => {
    sources.delete(source);
  };
};
function collect(first, ...sets) {
  const rules = new Set(first);
  for (const sources of sets) {
    for (const source of sources) {
      for (const rule2 of source()) {
        if (rule2 && !rule2.includes("<")) rules.add(rule2);
      }
    }
  }
  return [...rules].join("\n\n");
}
function registerHostFontFaceCss(source) {
  return register(host, source);
}
function registerEmbeddedFontFaceCss(source) {
  return register(embedded, source);
}
function collectHostFontFaceCss() {
  return collect([], host);
}
function collectDeckAndHostFontFaceCss(first = []) {
  return collect(first, embedded, host);
}
var OUTLINE_VIEW_ATTR = "data-pptx-outline-view";
var OUTLINE_ROW_ATTR = "data-pptx-outline-row";
var OUTLINE_SLIDE_ATTR = "data-pptx-outline-slide";
var OUTLINE_LEVEL_ATTR = "data-pptx-outline-level";
var MAX_PARAGRAPH_LEVEL = 8;
var TITLE_PH_TYPES = /* @__PURE__ */ new Set(["title", "ctrtitle"]);
var CHROME_PH_TYPES = /* @__PURE__ */ new Set(["ftr", "hdr", "dt", "sldnum"]);
var OUTLINE_TITLE_ELEMENT_NAME = "Title";
function placeholderType(element) {
  const nvPr = element.rawXml?.["p:nvSpPr"]?.["p:nvPr"];
  const ph = nvPr === void 0 || typeof nvPr === "string" ? void 0 : nvPr["p:ph"];
  if (ph === void 0) {
    return void 0;
  }
  const rawType = typeof ph === "object" && ph !== null ? ph["@_type"] : void 0;
  const type = typeof rawType === "string" ? rawType.trim().toLowerCase() : "";
  return type.length > 0 ? type : "body";
}
function isTextBearing(element) {
  return pptx.hasTextProperties(element);
}
function elementHasText(element) {
  if (!pptx.hasTextProperties(element)) {
    return false;
  }
  if (typeof element.text === "string" && element.text.trim().length > 0) {
    return true;
  }
  return (element.textSegments ?? []).some((segment) => segment.text.trim().length > 0);
}
function resolveSlideOutlineElements(slide) {
  const elements = (slide.elements ?? []).filter(isTextBearing);
  const placeholderTitle = elements.find((element) => {
    const type = placeholderType(element);
    return type !== void 0 && TITLE_PH_TYPES.has(type);
  });
  const placeholderBody = elements.filter((element) => {
    const type = placeholderType(element);
    return type !== void 0 && !TITLE_PH_TYPES.has(type) && !CHROME_PH_TYPES.has(type);
  });
  if (placeholderTitle || placeholderBody.length > 0) {
    return { title: placeholderTitle ?? null, body: placeholderBody };
  }
  const named = elements.find(
    (element) => (element.name ?? "").trim().toLowerCase() === OUTLINE_TITLE_ELEMENT_NAME.toLowerCase()
  );
  const withText = elements.filter(elementHasText);
  const title = named ?? withText[0] ?? null;
  return { title, body: withText.filter((element) => element !== title) };
}
function isBulletMarker(segment) {
  const bullet = segment.bulletInfo;
  if (!bullet) {
    return false;
  }
  if (bullet.autoNumType) {
    return bullet.paragraphIndex !== void 0 && chunkIFTSGHU2_cjs.isBulletMarkerSegment(segment);
  }
  const marker = bullet.char ? `${bullet.char} ` : bullet.imageRelId || bullet.imageDataUrl ? "\u{1F4CE} " : "\u2022 ";
  return segment.text === marker;
}
function isParagraphSeparator(segment) {
  return Boolean(segment.isParagraphBreak) || segment.text === "\n" && !segment.isLineBreak;
}
function groupElementParagraphs(element) {
  const withText = pptx.hasTextProperties(element) ? element : void 0;
  const segments = withText?.textSegments;
  if (!segments || segments.length === 0) {
    const style = { ...withText?.textStyle ?? {} };
    return (withText?.text ?? "").split("\n").map((text) => ({
      content: [{ text, style: { ...style } }]
    }));
  }
  const groups = [{ content: [] }];
  for (const segment of segments) {
    if (isParagraphSeparator(segment)) {
      groups.push({ content: [] });
      continue;
    }
    const current = groups[groups.length - 1];
    if (current.content.length === 0 && current.marker === void 0 && isBulletMarker(segment)) {
      current.marker = segment;
      continue;
    }
    current.content.push(segment);
  }
  return groups;
}
function paragraphGroupText(group) {
  return group.content.map((segment) => segment.isLineBreak ? " " : segment.text).join("");
}
function paragraphGroupLevel(group) {
  const first = group.marker ?? group.content[0];
  const level = first?.paragraphLevel;
  return typeof level === "number" && level > 0 ? Math.min(level, MAX_PARAGRAPH_LEVEL) : 0;
}
function readElementParagraphs(element) {
  const groups = groupElementParagraphs(element);
  const paragraphs = groups.map((group) => ({
    text: paragraphGroupText(group),
    level: paragraphGroupLevel(group)
  }));
  let last = paragraphs.length - 1;
  while (last >= 0 && paragraphs[last].text.length === 0) {
    last -= 1;
  }
  return paragraphs.slice(0, last + 1);
}
function outlineRowKey(slideId, elementId, paragraphIndex) {
  return `${slideId}|${elementId ?? "\0new-title"}|${paragraphIndex}`;
}
function pushElementRows(rows, element, kind, slide, slideIndex) {
  for (const [paragraphIndex, paragraph] of readElementParagraphs(element).entries()) {
    rows.push({
      key: outlineRowKey(slide.id, element.id, paragraphIndex),
      slideIndex,
      slideId: slide.id,
      kind,
      elementId: element.id,
      paragraphIndex,
      // A title always sits in the leftmost column; body text is pushed one
      // column right of it, so authored level 0 reads as outline level 1.
      level: kind === "title" ? 0 : paragraph.level + 1,
      text: paragraph.text
    });
  }
}
function buildOutline(slides) {
  const rows = [];
  for (const [slideIndex, slide] of slides.entries()) {
    const { title, body } = resolveSlideOutlineElements(slide);
    const before = rows.length;
    if (title) {
      pushElementRows(rows, title, "title", slide, slideIndex);
    }
    if (rows.length === before) {
      rows.push({
        key: outlineRowKey(slide.id, title?.id ?? null, 0),
        slideIndex,
        slideId: slide.id,
        kind: "title",
        elementId: title?.id ?? null,
        paragraphIndex: 0,
        level: 0,
        text: ""
      });
    }
    for (const element of body) {
      pushElementRows(rows, element, "body", slide, slideIndex);
    }
  }
  return rows;
}
function findOutlineRow(rows, key) {
  return rows.find((row) => row.key === key);
}
var MAX_PDF_SLIDES = 2e3;
function selectPdfSlides(slides, selection = {}) {
  const count = slides.length;
  const { includeHiddenSlides, slideIndexes, orderedSlideIndexes } = selection;
  if (orderedSlideIndexes) {
    return orderedSlideIndexes.filter(
      (index) => Number.isInteger(index) && index >= 0 && index < count && (includeHiddenSlides || !slides[index]?.hidden)
    ).slice(0, MAX_PDF_SLIDES);
  }
  if (slideIndexes) {
    const indexes = slideIndexes.filter((index) => Number.isInteger(index) && index >= 0 && index < count).sort((a, b) => a - b);
    return ui.selectPptxPdfSlides(slides, indexes, includeHiddenSlides).slice(0, MAX_PDF_SLIDES);
  }
  const from = Math.max(1, Math.floor(selection.from ?? 1));
  const to = Math.min(count, Math.floor(selection.to ?? count));
  if (!(from <= to)) return [];
  return ui.selectPptxPdfSlides(slides, { from: from - 1, to: to - 1 }, includeHiddenSlides).slice(
    0,
    MAX_PDF_SLIDES
  );
}

// src/pptx/render/export-tile-plan.ts
var MIN_TILE_DIM = 256;
function computeExportTilePlan(fullWidth, fullHeight, maxDim, maxArea = Number.POSITIVE_INFINITY) {
  const safeMax = Math.max(MIN_TILE_DIM, Math.floor(maxDim));
  const safeArea = Math.max(MIN_TILE_DIM * MIN_TILE_DIM, Math.floor(maxArea));
  const fw = Math.max(1, Math.round(fullWidth));
  const fh = Math.max(1, Math.round(fullHeight));
  if (fw <= safeMax && fh <= safeMax && fw * fh <= safeArea) {
    return {
      fullWidth: fw,
      fullHeight: fh,
      tiled: false,
      cols: 1,
      rows: 1,
      tiles: [{ col: 0, row: 0, x: 0, y: 0, width: fw, height: fh }]
    };
  }
  let cols = Math.ceil(fw / safeMax);
  let rows = Math.ceil(fh / safeMax);
  while (Math.ceil(fw / cols) * Math.ceil(fh / rows) > safeArea) {
    if (Math.ceil(fw / cols) >= Math.ceil(fh / rows)) cols++;
    else rows++;
  }
  const baseTileW = Math.ceil(fw / cols);
  const baseTileH = Math.ceil(fh / rows);
  const tiles = [];
  for (let row = 0; row < rows; row++) {
    const y = row * baseTileH;
    const height = Math.min(baseTileH, fh - y);
    for (let col = 0; col < cols; col++) {
      const x = col * baseTileW;
      const width = Math.min(baseTileW, fw - x);
      tiles.push({ col, row, x, y, width, height });
    }
  }
  return { fullWidth: fw, fullHeight: fh, tiled: true, cols, rows, tiles };
}
function tileRectToSourceRect(tile, scale) {
  const s = scale > 0 ? scale : 1;
  return {
    x: tile.x / s,
    y: tile.y / s,
    width: tile.width / s,
    height: tile.height / s
  };
}

// src/pptx/render/foreign-object-style-inline.ts
var EXCLUDED_STYLE_PROPERTIES = /* @__PURE__ */ new Set([
  "cursor",
  "caret-color",
  "user-select",
  "-webkit-user-select",
  "all"
]);
function buildInlineStyleText(computed) {
  const parts = [];
  for (let i = 0; i < computed.length; i++) {
    const prop = computed.item(i);
    if (EXCLUDED_STYLE_PROPERTIES.has(prop)) {
      continue;
    }
    const value = computed.getPropertyValue(prop);
    if (!value) {
      continue;
    }
    parts.push(`${prop}:${value}`);
  }
  return parts.join(";");
}
function inlineComputedStylesOnClone(liveRoot, cloneRoot, readComputedStyle) {
  const liveEl = liveRoot;
  const cloneEl = cloneRoot;
  cloneEl.setAttribute("style", buildInlineStyleText(readComputedStyle(liveEl)));
  const liveChildren = liveRoot.children;
  const cloneChildren = cloneRoot.children;
  const count = Math.min(liveChildren.length, cloneChildren.length);
  for (let i = 0; i < count; i++) {
    inlineComputedStylesOnClone(liveChildren[i], cloneChildren[i], readComputedStyle);
  }
}

// src/pptx/render/foreign-object-font-embed.ts
function collectFontFaceCss(doc) {
  const blocks = [];
  const styles = doc.querySelectorAll("style");
  for (let i = 0; i < styles.length; i++) {
    const text = styles[i].textContent ?? "";
    if (text.includes("@font-face")) {
      blocks.push(text);
    }
  }
  const host2 = collectHostFontFaceCss();
  if (host2) {
    blocks.push(host2);
  }
  return blocks.join("\n\n");
}
async function fetchTextIfCrossOriginSafe(url) {
  try {
    const response = await fetch(url, { mode: "cors" });
    if (!response.ok) {
      return null;
    }
    return await response.text();
  } catch {
    return null;
  }
}
var FONT_FACE_URL_PATTERN = /url\(\s*(?:"([^"]*)"|'([^']*)'|([^"')\s]+))\s*\)/gu;
async function inlineFontFaceUrls(css, fetchDataUrl) {
  const urls = /* @__PURE__ */ new Set();
  for (const match of css.matchAll(FONT_FACE_URL_PATTERN)) {
    const raw = match[1] ?? match[2] ?? match[3];
    if (raw && (raw.startsWith("http:") || raw.startsWith("https:"))) {
      urls.add(raw);
    }
  }
  if (urls.size === 0) {
    return { css, allEmbedded: true };
  }
  const resolved = await Promise.all(
    Array.from(urls, async (url) => [url, await fetchDataUrl(url)])
  );
  let inlined = css;
  let allEmbedded = true;
  for (const [url, dataUrl] of resolved) {
    if (dataUrl) {
      inlined = inlined.split(url).join(dataUrl);
    } else {
      allEmbedded = false;
    }
  }
  return { css: inlined, allEmbedded };
}
async function collectExternalFontFaceCss(doc, fetchDataUrl) {
  const links = doc.querySelectorAll('link[rel="stylesheet"]');
  const blocks = [];
  let allEmbedded = true;
  for (let i = 0; i < links.length; i++) {
    const href = links[i].getAttribute("href");
    if (!href || !(href.startsWith("http:") || href.startsWith("https:"))) {
      continue;
    }
    const css = await fetchTextIfCrossOriginSafe(href);
    if (!css) {
      allEmbedded = false;
      continue;
    }
    const inlined = await inlineFontFaceUrls(css, fetchDataUrl);
    blocks.push(inlined.css);
    if (!inlined.allEmbedded) {
      allEmbedded = false;
    }
  }
  return { css: blocks.join("\n\n"), allEmbedded };
}

// src/pptx/render/foreign-object-image-embed.ts
async function fetchAsDataUrl(url) {
  try {
    const response = await fetch(url, { mode: url.startsWith("blob:") ? "same-origin" : "cors" });
    if (!response.ok) {
      return null;
    }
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
function extractCssUrl(value) {
  const start = value.indexOf("url(");
  if (start === -1) {
    return null;
  }
  const contents = value.slice(start + "url(".length).trimStart();
  const quote = contents[0];
  if (quote === '"' || quote === "'") {
    const end2 = contents.indexOf(quote, 1);
    if (end2 === -1 || !contents.slice(end2 + 1).trimStart().startsWith(")")) {
      return null;
    }
    return contents.slice(1, end2);
  }
  const end = contents.indexOf(")");
  if (end === -1) {
    return null;
  }
  const url = contents.slice(0, end).trimEnd();
  return url && !url.includes('"') && !url.includes("'") && !url.includes(" ") && !url.includes("	") ? url : null;
}
function needsEmbedding(url) {
  return url.startsWith("blob:") || url.startsWith("http:") || url.startsWith("https:");
}
async function runImgTask(img, src) {
  const dataUrl = await fetchAsDataUrl(src);
  if (!dataUrl) {
    return false;
  }
  img.setAttribute("src", dataUrl);
  return true;
}
async function runSvgImageTask(svgImg, href) {
  const dataUrl = await fetchAsDataUrl(href);
  if (!dataUrl) {
    return false;
  }
  svgImg.setAttribute("href", dataUrl);
  svgImg.removeAttribute("xlink:href");
  return true;
}
async function runBackgroundTask(el, bg, url) {
  const dataUrl = await fetchAsDataUrl(url);
  if (!dataUrl) {
    return false;
  }
  el.style.backgroundImage = bg.replace(url, dataUrl);
  return true;
}
async function embedImagesOnClone(root) {
  const tasks = [];
  for (const img of root.querySelectorAll("img")) {
    const src = img.getAttribute("src") ?? "";
    if (needsEmbedding(src)) {
      tasks.push(() => runImgTask(img, src));
    }
  }
  for (const svgImg of root.querySelectorAll("image")) {
    const href = svgImg.getAttribute("href") ?? svgImg.getAttribute("xlink:href") ?? "";
    if (needsEmbedding(href)) {
      tasks.push(() => runSvgImageTask(svgImg, href));
    }
  }
  const withBackground = [root, ...Array.from(root.querySelectorAll("*"))];
  for (const el of withBackground) {
    const bg = el.style.backgroundImage;
    if (!bg || bg === "none") {
      continue;
    }
    const url = extractCssUrl(bg);
    if (url && needsEmbedding(url)) {
      tasks.push(() => runBackgroundTask(el, bg, url));
    }
  }
  const results = await Promise.all(tasks.map((task) => task()));
  const unembeddableCount = results.filter((embedded2) => !embedded2).length;
  return { allEmbedded: unembeddableCount === 0, unembeddableCount };
}
var STYLE_ID = "ooxml-symbol-fallback";
var rule;
var injecting;
function loadSymbolFallbackCss() {
  rule ??= import('./symbol-fallback-css-K3WXYLNC.cjs').then(
    (module) => module.SYMBOL_FALLBACK_CSS,
    (error) => {
      rule = void 0;
      throw error;
    }
  );
  return rule;
}
function symbolFallbackSettled() {
  return injecting ?? Promise.resolve();
}
function inject(doc) {
  if (injecting || doc.getElementById(STYLE_ID)) return;
  const done = loadSymbolFallbackCss().then(
    (css) => {
      if (doc.getElementById(STYLE_ID)) return;
      const sheet = doc.createElement("style");
      sheet.id = STYLE_ID;
      sheet.textContent = css;
      doc.head.appendChild(sheet);
    },
    () => void 0
  );
  const pending = done.finally(() => {
    if (injecting === pending) injecting = void 0;
  });
  injecting = pending;
}
function withSymbolFallback(family) {
  if (typeof document !== "undefined") inject(document);
  return text.withSymbolFallbackFamily(family);
}

// src/pptx/render/foreign-object-svg-document.ts
function cssCdata(css) {
  return `<![CDATA[${css.replaceAll("]]>", "]]]]><![CDATA[>")}]]>`;
}
async function buildForeignObjectSvgBody(element, doc, options) {
  const prepared = await prepareForeignObjectClone(element, doc, options);
  return {
    bodyMarkup: foreignObjectBodyMarkup(
      new XMLSerializer().serializeToString(prepared.clone),
      prepared.fontFaceCss,
      options
    ),
    allEmbedded: prepared.allEmbedded,
    naturalWidth: options.width,
    naturalHeight: options.height
  };
}
async function prepareForeignObjectClone(element, doc, options = {}) {
  const { readComputedStyle = (el) => window.getComputedStyle(el) } = options;
  await chunkKCPJIUXR_cjs.settleThreeViews(element);
  const clone = element.cloneNode(true);
  chunkFI2ATACZ_cjs.withAuthoredStrokeWidths(
    element,
    () => inlineComputedStylesOnClone(element, clone, readComputedStyle)
  );
  chunkKCPJIUXR_cjs.snapshotThreeViewsIntoClone(element, clone);
  chunkKCPJIUXR_cjs.prepareExportClone(clone);
  if (options.untransformedRoot)
    for (const property of ["transform", "translate", "rotate", "scale"])
      clone.style.setProperty(property, "none");
  const [{ allEmbedded: imagesEmbedded }, externalFonts] = await Promise.all([
    embedImagesOnClone(clone),
    options.externalFonts ?? collectExternalFontFaceCss(doc, fetchAsDataUrl),
    // The bundled symbol face joins the page once its data loads: copy it with the rest.
    symbolFallbackSettled()
  ]);
  const allEmbedded = imagesEmbedded && externalFonts.allEmbedded;
  const fontFaceCss = [collectFontFaceCss(doc), externalFonts.css].filter(Boolean).join("\n\n");
  return { clone, fontFaceCss, allEmbedded };
}
function foreignObjectBodyMarkup(cloneMarkup, fontFaceCss, options) {
  const { width, height, backgroundColor } = options;
  const defs = fontFaceCss ? `<defs><style type="text/css">${cssCdata(fontFaceCss)}</style></defs>` : "";
  const bgRect = backgroundColor ? `<rect width="${width}" height="${height}" fill="${chunk23WEOWLT_cjs.escapeSvgAttr(backgroundColor)}" />` : "";
  return [
    defs,
    bgRect,
    `<foreignObject x="0" y="0" width="${width}" height="${height}">`,
    `<div xmlns="http://www.w3.org/1999/xhtml" style="width:${width}px;height:${height}px;overflow:hidden;">`,
    // This becomes XML, not HTML: retain nested SVG namespaces and close void elements.
    cloneMarkup,
    "</div>",
    "</foreignObject>"
  ].join("");
}
function wrapForeignObjectSvg(bodyMarkup, tile) {
  const { viewBoxX, viewBoxY, viewBoxWidth, viewBoxHeight, outputWidth, outputHeight } = tile;
  return `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${Number(outputWidth)}" height="${Number(outputHeight)}" viewBox="${Number(viewBoxX)} ${Number(viewBoxY)} ${Number(viewBoxWidth)} ${Number(viewBoxHeight)}">${bodyMarkup}</svg>`;
}

exports.EXCLUDED_STYLE_PROPERTIES = EXCLUDED_STYLE_PROPERTIES;
exports.MAX_PARAGRAPH_LEVEL = MAX_PARAGRAPH_LEVEL;
exports.MAX_PDF_SLIDES = MAX_PDF_SLIDES;
exports.OUTLINE_LEVEL_ATTR = OUTLINE_LEVEL_ATTR;
exports.OUTLINE_ROW_ATTR = OUTLINE_ROW_ATTR;
exports.OUTLINE_SLIDE_ATTR = OUTLINE_SLIDE_ATTR;
exports.OUTLINE_TITLE_ELEMENT_NAME = OUTLINE_TITLE_ELEMENT_NAME;
exports.OUTLINE_VIEW_ATTR = OUTLINE_VIEW_ATTR;
exports.buildForeignObjectSvgBody = buildForeignObjectSvgBody;
exports.buildInlineStyleText = buildInlineStyleText;
exports.buildOutline = buildOutline;
exports.collectDeckAndHostFontFaceCss = collectDeckAndHostFontFaceCss;
exports.collectExternalFontFaceCss = collectExternalFontFaceCss;
exports.collectFontFaceCss = collectFontFaceCss;
exports.collectHostFontFaceCss = collectHostFontFaceCss;
exports.computeExportTilePlan = computeExportTilePlan;
exports.cssCdata = cssCdata;
exports.embedImagesOnClone = embedImagesOnClone;
exports.extractCssUrl = extractCssUrl;
exports.fetchAsDataUrl = fetchAsDataUrl;
exports.findOutlineRow = findOutlineRow;
exports.foreignObjectBodyMarkup = foreignObjectBodyMarkup;
exports.groupElementParagraphs = groupElementParagraphs;
exports.inlineComputedStylesOnClone = inlineComputedStylesOnClone;
exports.outlineRowKey = outlineRowKey;
exports.paragraphGroupText = paragraphGroupText;
exports.prepareForeignObjectClone = prepareForeignObjectClone;
exports.readElementParagraphs = readElementParagraphs;
exports.registerEmbeddedFontFaceCss = registerEmbeddedFontFaceCss;
exports.registerHostFontFaceCss = registerHostFontFaceCss;
exports.resolveSlideOutlineElements = resolveSlideOutlineElements;
exports.selectPdfSlides = selectPdfSlides;
exports.tileRectToSourceRect = tileRectToSourceRect;
exports.withSymbolFallback = withSymbolFallback;
exports.wrapForeignObjectSvg = wrapForeignObjectSvg;

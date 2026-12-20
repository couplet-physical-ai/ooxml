import { suppressedLineNumberParagraphs, createPageDecorator, renderPrintLayout } from './chunk-H26HB43J.js';
import { createCanvasMeasurer } from './chunk-SJPO6FLV.js';
import { localPreference } from './chunk-T6EMGSYR.js';
import { onFontSetChange } from './chunk-XGNGEFUC.js';
import { themedPageBorders, displayedPageColor, pageGradientSvg, pagePatternSvg } from 'ooxml-core/docx/ui';
import { loadWordHyphenation, reviewDocumentFormatting, reviewFormattingWarnings, listRevisions } from 'ooxml-core/docx';
import { createLayoutSession, finalReviewStructure, printBlockPages } from 'ooxml-core/docx/layout';

var PROPERTIES = ["--dve-page-image", "--dve-page-image-size", "--dve-page-image-repeat"], cssUrl = (url) => `url("${url.replace(/["\\\n]/g, (c) => `\\${c}`)}")`;
function applyPrintPageFill(element, model, pictureUrl) {
  let fill = model.pageFill, image;
  if (fill?.kind === "gradient") {
    let svg = pageGradientSvg(fill.gradient, 100, 100);
    image = cssUrl(`data:image/svg+xml,${encodeURIComponent(svg)}`);
  } else if (fill?.kind === "pattern")
    image = cssUrl(`data:image/svg+xml,${encodeURIComponent(pagePatternSvg(fill))}`);
  else if (fill?.kind === "picture") {
    let url = pictureUrl?.(fill.partName, fill.contentType);
    url && (image = cssUrl(url));
  }
  if (!image || !fill) {
    for (let name of PROPERTIES) element.style.removeProperty(name);
    return;
  }
  let tile = fill.kind === "pattern" || fill.kind === "picture" && fill.tile;
  element.style.setProperty("--dve-page-image", image), element.style.setProperty("--dve-page-image-size", tile ? "auto" : "100% 100%"), element.style.setProperty("--dve-page-image-repeat", tile ? "repeat" : "no-repeat");
}

// src/docx/print-layout-view.ts
var RELAYOUT_DELAY_MS = 32;
function createPrintLayoutController(scrollContainer, onRequestCursor, pictureUrl, onLayout, getReviewMode = () => "all", isEditing = () => false, getFieldOptions = () => ({})) {
  let measurer = createCanvasMeasurer(), session = createLayoutSession(measurer, { incremental: true }), lastModel = null, fonts = typeof document > "u" ? void 0 : document.fonts, stopFontWatch, onFontsLoaded = () => {
    measurer = createCanvasMeasurer(), session = createLayoutSession(measurer, { incremental: true });
    let model = pendingModel ?? lastModel;
    model && !element.hidden && (timer && clearTimeout(timer), timer = void 0, pendingModel = null, relayout(model));
  }, element = document.createElement("div");
  element.className = "dve-print-pages", element.hidden = true;
  let handle = null, result = null, currentPage = 1, version = 0, timer, pendingModel = null, projectionWarnings = [], pageSheets = [], pageForBlock, pinnedPage, editorPage, pins = () => [pinnedPage, editorPage], beforePrint = () => {
    element.isConnected && !element.hidden && handle?.renderAll();
  }, afterPrint = () => {
    element.isConnected && !element.hidden && handle?.showPages(currentPage - 1, pins());
  }, connection = "new", held = false, heldModel = null, englishHyphenation, dictionaryLoad, plainPageContext;
  function relayout(model) {
    if (held) {
      heldModel = model;
      return;
    }
    lastModel = model;
    let requested = loadWordHyphenation(model);
    requested && !englishHyphenation && requested !== dictionaryLoad && (dictionaryLoad = requested, requested.then((dictionary2) => {
      englishHyphenation = dictionary2, dictionary2 && lastModel && !pendingModel && !element.hidden && connection !== "disconnected" && relayout(lastModel);
    }));
    let dictionary = requested && englishHyphenation, mode = getReviewMode(), joined = /* @__PURE__ */ new Set();
    mode === "final" && (model = finalReviewStructure(model, (id) => joined.add(id)));
    let projected = reviewDocumentFormatting(model, mode);
    model = projected.model, result = session.layoutDocumentModel(model, {
      reviewDisplayMode: mode,
      reviewProjected: true,
      refreshPageReferences: true,
      ...getFieldOptions(),
      ...dictionary && { englishHyphenation: dictionary }
    }), projectionWarnings = reviewFormattingWarnings(projected.diagnostics), (mode === "simple" || mode === "original") && listRevisions(model).some(
      (revision) => revision.runIndex === void 0 && revision.kind !== "paragraphChange"
    ) && projectionWarnings.push(
      "Print Layout retains revised paragraph marks; merging them for review display is not yet supported."
    ), result.approximations = [.../* @__PURE__ */ new Set([...result.approximations, ...projectionWarnings])];
    let pages = result.pages;
    pageForBlock = printBlockPages(result), pinnedPage = void 0;
    let simpleDecorations = joined.size === 0 && (model.sections?.length ?? 0) <= 1 && !model.sections?.some(
      (section2) => section2.headers || section2.footers || section2.pageBorders || section2.lineNumberSettings
    ), section = model.sections?.[0], storySettings = [
      model.evenAndOddHeaders,
      section?.titlePage,
      section?.pageNumbering?.start,
      section?.headerDistanceTwips,
      section?.footerDistanceTwips
    ], reusePlainPages = simpleDecorations && plainPageContext?.measurer === measurer && plainPageContext.mode === mode && plainPageContext.sections === model.sections && storySettings.every((value, index) => value === plainPageContext?.storySettings[index]);
    plainPageContext = simpleDecorations ? { sections: model.sections, storySettings, measurer, mode } : void 0;
    let options = {
      virtual: pages.length > 10,
      deferInitialShow: pages.length > 10,
      reusePlainPages,
      model,
      measurer,
      readOnlyParagraphs: joined,
      onPageRender: createPageDecorator(
        model,
        pages,
        /* @__PURE__ */ new Date(),
        pictureUrl,
        mode,
        measurer,
        dictionary
      ),
      lineNumbers: (model.sections ?? []).map(
        (section2) => section2.lineNumberSettings && section2.rightToLeft ? { ...section2.lineNumberSettings, rightToLeft: true } : section2.lineNumberSettings
      ),
      pageBorders: (model.sections ?? []).map(
        (section2) => themedPageBorders(section2.pageBorders, model.theme)
      ),
      suppressedLineNumberParagraphs: suppressedLineNumberParagraphs(model)
    };
    handle ? handle.update(result, options) : (handle = renderPrintLayout(result, pictureUrl, options), element.prepend(handle.element));
    let pageColor = displayedPageColor(model);
    pageColor ? handle.element.style.setProperty("--dve-page-color", `#${pageColor}`) : handle.element.style.removeProperty("--dve-page-color"), applyPrintPageFill(handle.element, model, pictureUrl), pageSheets = [...handle.element.querySelectorAll(".dve-print-page")], version++, pagePositionDirty = true, refreshCurrentPage(true), onLayout?.();
  }
  function onClick(event) {
    if (isEditing() || !handle || !(event.target instanceof Element)) return;
    let hit = handle.resolveClick(event.target, event.clientX);
    hit && onRequestCursor(hit.blockId, hit.offset);
  }
  element.addEventListener("click", onClick);
  let pagePositionDirty = true, markPagePositionDirty = () => {
    pagePositionDirty = true;
  };
  function refreshCurrentPage(force = true) {
    let pages = pageSheets;
    if (!pages.length) {
      currentPage = 1, pagePositionDirty = false;
      return;
    }
    if (!force && !pagePositionDirty) return;
    pagePositionDirty = false;
    let anchor = scrollContainer.getBoundingClientRect().top + scrollContainer.clientHeight / 3, low = 0, high = pages.length;
    for (; low < high; ) {
      let mid = low + high >>> 1;
      pages[mid].getBoundingClientRect().top < anchor ? low = mid + 1 : high = mid;
    }
    let after = Math.min(low, pages.length - 1), before = Math.max(0, after - 1);
    currentPage = (Math.abs(pages[before].getBoundingClientRect().top - anchor) <= Math.abs(pages[after].getBoundingClientRect().top - anchor) ? before : after) + 1, handle?.showPages(currentPage - 1, pins());
  }
  return {
    element,
    resolveClick: (target, clientX) => handle?.resolveClick(target, clientX) ?? null,
    setActive(active) {
      element.hidden = !active, active ? pagePositionDirty = true : (timer && clearTimeout(timer), timer = void 0, pendingModel = null);
    },
    remeasure: onFontsLoaded,
    reset() {
      timer && clearTimeout(timer), timer = void 0, pendingModel = null, lastModel = null, heldModel = null, held = false, editorPage = void 0, pinnedPage = void 0, result = null, pageSheets = [], pageForBlock = void 0, currentPage = 1, pagePositionDirty = true, projectionWarnings = [], plainPageContext = void 0, session = createLayoutSession(measurer, { incremental: true }), handle?.dispose(), handle = null;
    },
    relayoutNow(model) {
      timer && clearTimeout(timer), timer = void 0, pendingModel = null, relayout(model);
    },
    scheduleRelayout(model) {
      pendingModel = model, timer === void 0 && (timer = setTimeout(() => {
        timer = void 0;
        let latest = pendingModel;
        pendingModel = null, latest && relayout(latest);
      }, RELAYOUT_DELAY_MS));
    },
    holdLayout(value, page) {
      held = value, editorPage = value ? page : void 0;
      let latest = heldModel ?? lastModel;
      heldModel = null, !value && latest && !element.hidden && relayout(latest);
    },
    refreshCurrentPage,
    pageStatus() {
      return result ? { current: currentPage, total: result.pages.length } : null;
    },
    pageElements: () => [...pageSheets],
    pageSnapshot: (index) => handle?.pageSnapshot(index),
    ensureBlock(id, offset) {
      pinnedPage = pageForBlock?.(id, offset), handle?.showPages(currentPage - 1, pins());
    },
    revealDrawing(drawing) {
      let { blockId } = drawing, page = drawing.kind === "float" ? result?.pages.findIndex(
        (sheet) => sheet.floats?.some(
          (float) => float.blockId === blockId && float.index === drawing.index
        )
      ) : pageForBlock?.(blockId, drawing.offset);
      if (page === void 0 || page < 0) return;
      handle?.showPages(currentPage - 1, [...pins(), page]);
      let block = `[data-block-id="${CSS.escape(blockId)}"]`, selector = drawing.kind === "float" ? `.dve-print-float${block}[data-float-index="${drawing.index}"]` : `.dve-print-line${block} .dve-print-picture[data-source-start="${drawing.offset}"]`;
      pageSheets[page]?.querySelector(selector)?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    },
    layoutVersion: () => version,
    scrollToPage(page) {
      let target = pageSheets[page - 1];
      target && (currentPage = page, handle?.showPages(page - 1, pins()), target.scrollIntoView?.({ block: "start" }));
    },
    approximations() {
      return result?.approximations ?? [];
    },
    print(model, note) {
      timer && clearTimeout(timer), timer = void 0, pendingModel = null, relayout(model);
      for (let warning of projectionWarnings) note(warning);
      handle?.renderAll();
      let wasHidden = element.hidden;
      element.hidden = false;
      try {
        printLayoutResult(result, note);
      } finally {
        element.hidden = wasHidden, handle?.showPages(currentPage - 1, pins());
      }
    },
    connect() {
      connection !== "connected" && (connection === "disconnected" && (measurer = createCanvasMeasurer(), session = createLayoutSession(measurer, { incremental: true })), connection = "connected", stopFontWatch = onFontSetChange(fonts, onFontsLoaded), scrollContainer.addEventListener("scroll", markPagePositionDirty, { passive: true }), window.addEventListener("resize", markPagePositionDirty, { passive: true }), window.addEventListener("beforeprint", beforePrint), window.addEventListener("afterprint", afterPrint));
    },
    disconnect() {
      connection === "connected" && (connection = "disconnected", timer && clearTimeout(timer), timer = void 0, pendingModel = null, stopFontWatch?.(), stopFontWatch = void 0, scrollContainer.removeEventListener("scroll", markPagePositionDirty), window.removeEventListener("resize", markPagePositionDirty), window.removeEventListener("beforeprint", beforePrint), window.removeEventListener("afterprint", afterPrint));
    }
  };
}
function printLayoutResult(result, note) {
  let first = result?.pages[0];
  if (!result || !first) return;
  result.pages.some((page) => page.widthPx !== first.widthPx || page.heightPx !== first.heightPx) && note(
    "Printing uses the first page\u2019s size for @page; mixed page sizes across sections print at one size."
  );
  let style = document.createElement("style");
  style.textContent = `@page { size: ${first.widthPx / 96}in ${first.heightPx / 96}in; margin: 0; }`, document.head.append(style), window.print(), style.remove();
}

// src/docx/mailings/recipient-preferences.ts
var RECIPIENT_DELIMITERS = [
  { value: "auto", label: "Automatic" },
  { value: ",", label: "Comma" },
  { value: ";", label: "Semicolon" },
  { value: "	", label: "Tab" }
], DEFAULT_RECIPIENT_DELIMITER = "auto", preference = localPreference(
  "ooxml.docx.recipientCsvDelimiter",
  (value) => RECIPIENT_DELIMITERS.find((choice) => choice.value === value)?.value ?? DEFAULT_RECIPIENT_DELIMITER
), readRecipientDelimiter = preference.get;
function writeRecipientDelimiter(value) {
  let choice = RECIPIENT_DELIMITERS.find((item) => item.value === value);
  choice && preference.set(choice.value);
}

export { DEFAULT_RECIPIENT_DELIMITER, RECIPIENT_DELIMITERS, createPrintLayoutController, readRecipientDelimiter, writeRecipientDelimiter };

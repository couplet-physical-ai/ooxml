'use strict';

var i18n = require('ooxml-core/i18n');

// src/ribbon/ribbon-tab-cue-label.ts
var cueLabels = {
  en: "More tabs",
  fr: "Autres onglets",
  de: "Weitere Registerkarten",
  es: "M\xE1s pesta\xF1as",
  "zh-CN": "\u66F4\u591A\u9009\u9879\u5361",
  ja: "\u305D\u306E\u4ED6\u306E\u30BF\u30D6",
  ko: "\uD0ED \uB354 \uBCF4\uAE30"
};
var locales = Object.keys(cueLabels);
var ribbonTabCueLabel = (locale) => cueLabels[i18n.normalizeLocale(locale, locales, "en")];

// src/ribbon/ribbon-tab-cue.ts
function wireRibbonTabCue(ribbon, label = () => ribbon.getAttribute("overflow-label") || ribbonTabCueLabel(ribbon.dataset.editorLocale ?? "en")) {
  const doc = ribbon.ownerDocument;
  const view = doc.defaultView;
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "tab-scroll-more";
  button.slot = "end";
  button.hidden = true;
  ribbon.append(button);
  let list = null;
  let frame = 0;
  const sync = () => {
    frame = 0;
    const strip = list;
    const reserved = button.assignedSlot?.getBoundingClientRect().width ?? 0;
    const overflow = !!strip && strip.scrollWidth - strip.clientWidth - reserved > 1;
    const atStart = !strip || strip.scrollLeft <= 1;
    const atEnd = !strip || strip.scrollLeft >= strip.scrollWidth - strip.clientWidth - 1;
    ribbon.toggleAttribute("data-tabs-start", overflow && !atStart);
    ribbon.toggleAttribute("data-tabs-end", overflow && !atEnd);
    button.hidden = !overflow;
    const text = label();
    button.setAttribute("aria-label", text);
    button.title = text;
    const direction = overflow && atEnd ? "\u2039" : "\u203A";
    if (button.textContent !== direction) button.textContent = direction;
  };
  const schedule = () => {
    if (!frame && view) frame = view.requestAnimationFrame(sync);
  };
  const resize = view && "ResizeObserver" in view ? new view.ResizeObserver(schedule) : void 0;
  const attach = () => {
    const found = ribbon.shadowRoot?.querySelector('[role="tablist"]') ?? null;
    if (found === list) return;
    list?.removeEventListener("scroll", schedule);
    resize?.disconnect();
    list = found;
    list?.addEventListener("scroll", schedule, { passive: true });
    if (list) resize?.observe(list);
    resize?.observe(ribbon);
    schedule();
  };
  button.addEventListener("mousedown", (event) => event.preventDefault());
  button.addEventListener("click", () => {
    const strip = list;
    if (!strip) return;
    const end = strip.scrollWidth - strip.clientWidth - 2;
    const left = strip.scrollLeft >= end ? 0 : strip.scrollLeft + strip.clientWidth * 0.8;
    strip.scrollTo({ left, behavior: "smooth" });
  });
  const ready = ribbon.updateComplete;
  let disposed = false;
  void ready?.then(() => {
    if (!disposed) attach();
  });
  const mutation = view && "MutationObserver" in view ? new view.MutationObserver(() => (attach(), schedule())) : void 0;
  mutation?.observe(ribbon, {
    childList: true,
    attributes: true,
    subtree: true,
    attributeFilter: ["data-label", "data-tab-hidden", "overflow-label", "data-editor-locale"]
  });
  attach();
  return () => {
    disposed = true;
    if (frame) view?.cancelAnimationFrame(frame);
    list?.removeEventListener("scroll", schedule);
    resize?.disconnect();
    mutation?.disconnect();
    button.remove();
  };
}

exports.wireRibbonTabCue = wireRibbonTabCue;

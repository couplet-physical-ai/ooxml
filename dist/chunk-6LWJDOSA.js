import { normalizeLocale } from 'ooxml-core/i18n';

// src/ribbon/ribbon-tab-cue-label.ts
var cueLabels = {
  en: "More tabs",
  fr: "Autres onglets",
  de: "Weitere Registerkarten",
  es: "M\xE1s pesta\xF1as",
  "zh-CN": "\u66F4\u591A\u9009\u9879\u5361",
  ja: "\u305D\u306E\u4ED6\u306E\u30BF\u30D6",
  ko: "\uD0ED \uB354 \uBCF4\uAE30"
}, locales = Object.keys(cueLabels), ribbonTabCueLabel = (locale) => cueLabels[normalizeLocale(locale, locales, "en")];

// src/ribbon/ribbon-tab-cue.ts
function wireRibbonTabCue(ribbon, label = () => ribbon.getAttribute("overflow-label") || ribbonTabCueLabel(ribbon.dataset.editorLocale ?? "en")) {
  let doc = ribbon.ownerDocument, view = doc.defaultView, button = doc.createElement("button");
  button.type = "button", button.className = "tab-scroll-more", button.slot = "end", button.hidden = true, ribbon.append(button);
  let list = null, frame = 0, sync = () => {
    frame = 0;
    let strip = list, reserved = button.assignedSlot?.getBoundingClientRect().width ?? 0, overflow = !!strip && strip.scrollWidth - strip.clientWidth - reserved > 1, atStart = !strip || strip.scrollLeft <= 1, atEnd = !strip || strip.scrollLeft >= strip.scrollWidth - strip.clientWidth - 1;
    ribbon.toggleAttribute("data-tabs-start", overflow && !atStart), ribbon.toggleAttribute("data-tabs-end", overflow && !atEnd), button.hidden = !overflow;
    let text = label();
    button.setAttribute("aria-label", text), button.title = text;
    let direction = overflow && atEnd ? "\u2039" : "\u203A";
    button.textContent !== direction && (button.textContent = direction);
  }, schedule = () => {
    !frame && view && (frame = view.requestAnimationFrame(sync));
  }, resize = view && "ResizeObserver" in view ? new view.ResizeObserver(schedule) : void 0, attach = () => {
    let found = ribbon.shadowRoot?.querySelector('[role="tablist"]') ?? null;
    found !== list && (list?.removeEventListener("scroll", schedule), resize?.disconnect(), list = found, list?.addEventListener("scroll", schedule, { passive: true }), list && resize?.observe(list), resize?.observe(ribbon), schedule());
  };
  button.addEventListener("mousedown", (event) => event.preventDefault()), button.addEventListener("click", () => {
    let strip = list;
    if (!strip) return;
    let end = strip.scrollWidth - strip.clientWidth - 2, left = strip.scrollLeft >= end ? 0 : strip.scrollLeft + strip.clientWidth * 0.8;
    strip.scrollTo({ left, behavior: "smooth" });
  });
  let ready = ribbon.updateComplete, disposed = false;
  ready?.then(() => {
    disposed || attach();
  });
  let mutation = view && "MutationObserver" in view ? new view.MutationObserver(() => (attach(), schedule())) : void 0;
  return mutation?.observe(ribbon, {
    childList: true,
    attributes: true,
    subtree: true,
    attributeFilter: ["data-label", "data-tab-hidden", "overflow-label", "data-editor-locale"]
  }), attach(), () => {
    disposed = true, frame && view?.cancelAnimationFrame(frame), list?.removeEventListener("scroll", schedule), resize?.disconnect(), mutation?.disconnect(), button.remove();
  };
}

export { ribbonTabCueLabel, wireRibbonTabCue };

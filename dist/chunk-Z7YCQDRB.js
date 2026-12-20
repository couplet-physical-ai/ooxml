import { EDITOR_LOCALES, strings } from './chunk-H5AT22L4.js';
import { normalizeLocale, interpolate } from 'ooxml-core/i18n';

// src/docx/automatic-spacing-label.ts
var AUTOMATIC_SPACING_LABEL = /^Automatic ([^(]+) lines \(([^)]+)\)$/;

// src/docx/ribbon-caption.ts
var IDEOGRAPHIC = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
function writeLargeCaption(caption, text, key = text) {
  caption.classList.add("ribbon-caption"), caption.dataset.captionKey = key;
  let words = text.split(/(\s+)/u);
  caption.replaceChildren(
    ...words.map((word) => {
      if (!word || /^\s+$/u.test(word) || IDEOGRAPHIC.test(word))
        return caption.ownerDocument.createTextNode(word);
      let span = caption.ownerDocument.createElement("span");
      return span.className = "ribbon-caption-word", span.textContent = word, span;
    })
  );
}
function isCaptionWord(element) {
  return element.classList.contains("ribbon-caption-word");
}

// src/docx/localization.ts
var tableTabTranslations;
async function loadTableLocalization() {
  tableTabTranslations ??= (await import('./table-tab-translations-7WVPNAIQ.js')).tableTabTranslations;
}
function normalizeEditorLocale(value) {
  return normalizeLocale(value, EDITOR_LOCALES, "en");
}
function translate(locale, key) {
  let base = strings[locale], table = locale === "en" ? void 0 : tableTabTranslations?.[locale];
  return base[key] ?? table?.[key] ?? strings.en[key] ?? key;
}
function translateTemplate(locale, key, values) {
  return interpolate(translate(locale, key), values);
}
function translateDynamic(locale, text) {
  if (text in strings.en) return translate(locale, text);
  if (locale === "en") return text;
  let line = /^(\d+(?:\.\d+)?) lines$/.exec(text);
  if (line)
    return translateTemplate(locale, Number(line[1]) === 1 ? "dyn.line" : "dyn.lines", {
      n: line[1] ?? ""
    });
  let automatic = AUTOMATIC_SPACING_LABEL.exec(text);
  if (automatic)
    return translateTemplate(locale, "dyn.automatic", {
      n: automatic[1] ?? "",
      ratio: automatic[2] ?? ""
    });
  let rule = /^(Exact|At least) (?:rule \(no amount\)|(.+) pt)$/.exec(text);
  if (rule) {
    let key = rule[1] === "Exact" ? "dyn.exact" : "dyn.atLeast";
    return rule[2] ? translateTemplate(locale, key, { n: rule[2] }) : translate(locale, `${key}Rule`);
  }
  return text;
}
function translateUiText(root, englishText) {
  return translate(
    normalizeEditorLocale(root.dataset.editorLocale),
    englishText
  );
}
function formatWordCount(locale, count) {
  return translateTemplate(locale, "status.words", {
    count: new Intl.NumberFormat(locale).format(count)
  });
}
function formatPageStatus(locale, current, total) {
  return translateTemplate(locale, "status.page", { current, total });
}
function languageName(locale, tag, english) {
  if (locale === "en") return english;
  try {
    return new Intl.DisplayNames([locale], {
      type: "language",
      languageDisplay: "standard"
    }).of(tag) ?? english;
  } catch {
    return english;
  }
}
function localeOf(element) {
  return normalizeEditorLocale(
    element.closest("[data-editor-locale]")?.dataset.editorLocale
  );
}
function localizeElement(root, locale) {
  for (let element of [root, ...root.querySelectorAll("*")]) {
    if (isCaptionWord(element)) continue;
    let captionKey = element.dataset.captionKey;
    if (captionKey !== void 0) {
      writeLargeCaption(
        element,
        captionKey in strings.en ? translateDynamic(locale, captionKey) : captionKey,
        captionKey
      );
      continue;
    }
    if (element.classList.contains("ribbon-group") && element.dataset.label) {
      let label = element.dataset.label, translated = translate(locale, label);
      element.dataset.caption = translated, element.setAttribute(
        "aria-label",
        translateTemplate(locale, "ribbon.groupControls", { group: translated })
      );
    }
    if (element.dataset.tabKey) {
      element.textContent = translate(locale, element.dataset.tabKey);
      continue;
    }
    element instanceof HTMLOptionElement && element.dataset.languageTag && (element.dataset.englishName ??= element.textContent ?? "", element.textContent = languageName(
      locale,
      element.dataset.languageTag,
      element.dataset.englishName
    ));
    let description = element.dataset.localeariadescription;
    description && element.setAttribute("aria-description", translate(locale, description));
    for (let attribute of ["aria-label", "title", "placeholder"]) {
      let property = `locale${attribute.replace("-", "")}`, value = element.dataset[property] ?? element.getAttribute(attribute);
      if (value && value in strings.en) {
        element.dataset[property] = value;
        let key = attribute === "aria-label" ? element.dataset.localename ?? value : value;
        element.setAttribute(attribute, translate(locale, key));
      }
    }
    for (let node of element.childNodes) {
      if (node.nodeType !== Node.TEXT_NODE || !node.textContent) continue;
      let text = node.textContent.trim(), holder = element;
      holder._localeText ??= /* @__PURE__ */ new Map();
      let original = holder._localeText.get(node) ?? text;
      !(original in strings.en) && !/^(?:\d+(?:\.\d+)? lines|Automatic |Exact |At least )/.test(original) || (holder._localeText.set(node, original), node.textContent = translateDynamic(locale, original));
    }
  }
}
var controlCache = /* @__PURE__ */ new WeakMap();
function findLocalizedControl(root, label) {
  let cache = controlCache.get(root), cached = cache?.get(label);
  if (cached?.isConnected && root.contains(cached) && (cached.getAttribute("aria-label") === label || cached.dataset.localearialabel === label))
    return cached;
  let found = root.querySelector(`[aria-label="${label}"], [data-localearialabel="${label}"]`);
  return found && (cache || controlCache.set(root, cache = /* @__PURE__ */ new Map()), cache.set(label, found)), found;
}

export { findLocalizedControl, formatPageStatus, formatWordCount, loadTableLocalization, localeOf, localizeElement, normalizeEditorLocale, translate, translateTemplate, translateUiText, writeLargeCaption };

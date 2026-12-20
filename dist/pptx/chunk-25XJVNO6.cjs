'use strict';

var chunkT4QQARNZ_cjs = require('./chunk-T4QQARNZ.cjs');
var i18n = require('ooxml-core/i18n');

// src/pptx/i18n/locale-catalog.ts
var LOCALE_CATALOG = [
  { code: "en", label: "English", nativeLabel: "English" },
  { code: "fr", label: "French", nativeLabel: "Fran\xE7ais" },
  { code: "es", label: "Spanish", nativeLabel: "Espa\xF1ol" },
  { code: "de", label: "German", nativeLabel: "Deutsch" },
  { code: "zh-CN", label: "Chinese (Simplified)", nativeLabel: "\u7B80\u4F53\u4E2D\u6587" },
  { code: "ja", label: "Japanese", nativeLabel: "\u65E5\u672C\u8A9E" },
  { code: "ko", label: "Korean", nativeLabel: "\uD55C\uAD6D\uC5B4" }
];

// src/pptx/i18n/alignment-labels.ts
var ALIGNMENT_LABEL_KEYS = {
  left: "pptx.ribbon.alignLeft",
  center: "pptx.ribbon.alignCenter",
  right: "pptx.ribbon.alignRight",
  top: "pptx.ribbon.alignTop",
  middle: "pptx.ribbon.alignMiddle",
  bottom: "pptx.ribbon.alignBottom"
};
function createTranslator(locale = "en", messages) {
  const active = messages?.[locale] ? locale : i18n.normalizeLocale(locale, Object.keys(messages ?? {}), "en");
  return i18n.createTranslator(
    messages?.[active],
    [active !== "en" ? messages?.en : void 0, chunkT4QQARNZ_cjs.translationsEn],
    { placeholder: "double", missing: chunkT4QQARNZ_cjs.keyToLabel }
  );
}

exports.ALIGNMENT_LABEL_KEYS = ALIGNMENT_LABEL_KEYS;
exports.LOCALE_CATALOG = LOCALE_CATALOG;
exports.createTranslator = createTranslator;

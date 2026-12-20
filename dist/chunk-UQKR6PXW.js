import { macroSecurityCopy } from './chunk-E3URSNEH.js';
import { optionText } from './chunk-H3QEETLK.js';
import { normalizeLocale } from 'ooxml-core/i18n';

// src/dialog/options-proofing.ts
var RULE_LABELS = {
  commonTypos: "Correct common English typos",
  symbols: "Replace text shortcuts with symbols",
  smartQuotes: "Replace straight quotes with smart quotes",
  dashes: "Replace hyphens with dashes",
  fractions: "Replace fractions with fraction characters",
  autoLists: "Start bulleted and numbered lists automatically"
};
function proofingCategory(context, settings, spelling) {
  let { t } = context, controls = Object.entries(RULE_LABELS).filter(([key]) => Object.hasOwn(settings, key)).map(([key, label]) => ({ kind: "toggle", key, label: t(label) }));
  return {
    id: "proofing",
    label: t("Proofing"),
    description: optionText(context, "Change how {product} corrects and formats your text."),
    sections: [
      {
        id: "autocorrect",
        title: t("AutoCorrect"),
        controls
      },
      {
        id: "spelling",
        title: t("Spelling"),
        controls: [
          {
            kind: "toggle",
            key: spelling.key,
            label: t("Check spelling as you type"),
            info: t(spelling.info)
          }
        ]
      }
    ]
  };
}
var ADD_IN_OPTIONS_COPY = {
  en: ["Office Add-ins", "View and manage Microsoft Office Add-ins.", "Manage Add-ins"],
  fr: [
    "Compl\xE9ments Office",
    "Affichez et g\xE9rez les compl\xE9ments Microsoft Office.",
    "G\xE9rer les compl\xE9ments"
  ],
  de: ["Office-Add-Ins", "Microsoft Office-Add-Ins anzeigen und verwalten.", "Add-Ins verwalten"],
  es: [
    "Complementos de Office",
    "Vea y administre los complementos de Microsoft Office.",
    "Administrar complementos"
  ],
  "zh-CN": ["Office \u52A0\u8F7D\u9879", "\u67E5\u770B\u548C\u7BA1\u7406 Microsoft Office \u52A0\u8F7D\u9879\u3002", "\u7BA1\u7406\u52A0\u8F7D\u9879"],
  ja: ["Office \u30A2\u30C9\u30A4\u30F3", "Microsoft Office \u30A2\u30C9\u30A4\u30F3\u3092\u8868\u793A\u304A\u3088\u3073\u7BA1\u7406\u3057\u307E\u3059\u3002", "\u30A2\u30C9\u30A4\u30F3\u306E\u7BA1\u7406"],
  ko: ["Office \uCD94\uAC00 \uAE30\uB2A5", "Microsoft Office \uCD94\uAC00 \uAE30\uB2A5\uC744 \uBCF4\uACE0 \uAD00\uB9AC\uD569\uB2C8\uB2E4.", "\uCD94\uAC00 \uAE30\uB2A5 \uAD00\uB9AC"]
}, LOCALES = ["en", "fr", "de", "es", "zh-CN", "ja", "ko"];
function addInOptionsSection(locale, open) {
  let [title, description, label] = ADD_IN_OPTIONS_COPY[normalizeLocale(locale, LOCALES, "en")];
  return {
    id: "office-add-ins",
    title,
    description,
    controls: [],
    ...open ? { action: { label, run: open } } : {}
  };
}
function addInOptionsCategory(locale, t, open) {
  return {
    id: "add-ins",
    label: t("Add-ins"),
    sections: [addInOptionsSection(locale, open)]
  };
}

// src/vba/options.ts
function macroSettingsSection(locale, disabled) {
  let strings = macroSecurityCopy(locale);
  return {
    id: "macro-settings",
    title: strings.securityTitle,
    description: disabled ? strings.securityOff : strings.securityOn,
    controls: []
  };
}

export { addInOptionsCategory, macroSettingsSection, proofingCategory };

'use strict';

// src/fonts/catalog.ts
var GROUP_LABEL_KEYS = {
  theme: "theme",
  embedded: "embedded",
  custom: "custom",
  all: "all"
};
function buildFontCatalog(input = {}) {
  const themeEntries = [];
  const claimed = /* @__PURE__ */ new Set();
  const claim = (family) => {
    const trimmed = family?.trim();
    if (!trimmed) {
      return void 0;
    }
    const key = trimmed.toLowerCase();
    if (claimed.has(key)) {
      return void 0;
    }
    claimed.add(key);
    return trimmed;
  };
  const heading = claim(input.themeFonts?.heading);
  if (heading) {
    themeEntries.push({ family: heading, themeRole: "heading" });
  }
  const body = claim(input.themeFonts?.body);
  if (body) {
    themeEntries.push({ family: body, themeRole: "body" });
  }
  const embedded = collect(input.embeddedFonts, claim);
  const custom = collect(input.customFonts, claim);
  const all = collect(input.allFonts, claim);
  return [
    { id: "theme", entries: themeEntries },
    { id: "embedded", entries: embedded },
    { id: "custom", entries: custom },
    { id: "all", entries: all }
  ].filter((group) => group.entries.length > 0).map((group) => ({
    ...group,
    labelKey: input.labelKeys?.[group.id] ?? GROUP_LABEL_KEYS[group.id]
  }));
}
function collect(families, claim) {
  const entries = [];
  for (const family of families ?? []) {
    const claimedFamily = claim(family);
    if (claimedFamily) {
      entries.push({ family: claimedFamily });
    }
  }
  return entries;
}

exports.buildFontCatalog = buildFontCatalog;

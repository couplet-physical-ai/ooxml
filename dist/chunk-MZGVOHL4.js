// src/fonts/catalog.ts
var GROUP_LABEL_KEYS = {
  theme: "theme",
  embedded: "embedded",
  custom: "custom",
  all: "all"
};
function buildFontCatalog(input = {}) {
  let themeEntries = [], claimed = /* @__PURE__ */ new Set(), claim = (family) => {
    let trimmed = family?.trim();
    if (!trimmed)
      return;
    let key = trimmed.toLowerCase();
    if (!claimed.has(key))
      return claimed.add(key), trimmed;
  }, heading = claim(input.themeFonts?.heading);
  heading && themeEntries.push({ family: heading, themeRole: "heading" });
  let body = claim(input.themeFonts?.body);
  body && themeEntries.push({ family: body, themeRole: "body" });
  let embedded = collect(input.embeddedFonts, claim), custom = collect(input.customFonts, claim), all = collect(input.allFonts, claim);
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
  let entries = [];
  for (let family of families ?? []) {
    let claimedFamily = claim(family);
    claimedFamily && entries.push({ family: claimedFamily });
  }
  return entries;
}

export { buildFontCatalog };

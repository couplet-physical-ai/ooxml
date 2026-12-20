import { buildFontCatalog } from './chunk-26IWUXNF.mjs';
import { COMMON_FONT_FAMILIES } from './chunk-SMSCEGAE.mjs';
import { findGoogleFontsFamily, getGoogleFontsVariants, resolveGoogleFontsFace } from 'ooxml-core/text';

var WEIGHT_NAMES = {
  100: "Thin",
  200: "ExtraLight",
  300: "Light",
  500: "Medium",
  600: "SemiBold",
  700: "Bold",
  800: "ExtraBold",
  900: "Black"
};
function buildFontCatalog2(input = {}) {
  const groups = buildFontCatalog({
    ...input,
    allFonts: input.allFonts ?? COMMON_FONT_FAMILIES,
    labelKeys: {
      theme: "pptx.font.group.theme",
      embedded: "pptx.font.group.embedded",
      custom: "pptx.font.group.custom",
      all: "pptx.font.group.all"
    }
  });
  if (!input.includeWeightVariants) return groups;
  const localFamilies = new Set(
    [...input.embeddedFonts ?? [], ...input.customFonts ?? []].map(
      (name) => name.trim().replace(/\s+/gu, " ").toLowerCase()
    )
  );
  return groups.map((group) => ({
    ...group,
    entries: group.entries.map((entry) => {
      const canonical = findGoogleFontsFamily(entry.family);
      if (!canonical || localFamilies.has(canonical.toLowerCase())) return entry;
      const variants = getGoogleFontsVariants(canonical).filter((face) => !face.italic).flatMap(({ weight }) => {
        const family = weight === 400 ? entry.family : `${canonical} ${WEIGHT_NAMES[weight]}`;
        const face = resolveGoogleFontsFace(family);
        return face?.family === canonical && (face.weight ?? 400) === weight ? [{ family, weight }] : [];
      });
      return variants.length ? { ...entry, variants } : entry;
    })
  }));
}
function resolveDefaultFontFamily(placeholderType, themeFonts, fallback = "Segoe UI") {
  const normalized = placeholderType?.trim().toLowerCase();
  const isHeading = normalized === "title" || normalized === "ctrtitle";
  const preferred = isHeading ? themeFonts?.heading : themeFonts?.body;
  return preferred?.trim() || themeFonts?.body?.trim() || themeFonts?.heading?.trim() || fallback;
}

export { buildFontCatalog2 as buildFontCatalog, resolveDefaultFontFamily };

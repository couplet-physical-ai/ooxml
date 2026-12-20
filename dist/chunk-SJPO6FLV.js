import { createReferenceTextMeasurer } from './chunk-NAKEBNZ7.js';
import { isFontFamilyInstalledLocally } from './chunk-47WTSTKU.js';
import { createFakeMeasurer, angsanaNewWidthEm, symbolBulletWidthEm, ligatureCss, wordFaceVerticalMetrics, wordOwnVerticalMetrics, cssFontStack } from 'ooxml-core/docx/layout';
import { smallCapsRuns } from 'ooxml-core/docx/ui';
import { typoLineGapEm, wordEastAsianLineMetrics } from 'ooxml-core/text';

// src/docx/print-font-style.ts
var familyKey = (family) => family.trim().replace(/^['"]|['"]$/g, "").toLowerCase();
function usesSyntheticItalic(family, bold, italic, faces = typeof document > "u" ? void 0 : document.fonts) {
  if (!family || !bold || !italic || !faces?.[Symbol.iterator]) return false;
  let name = familyKey(family.split(",")[0] ?? family), boldNormal = false, boldItalic = false;
  for (let face of faces) {
    if (familyKey(face.family) !== name) continue;
    let weights = face.weight.trim().split(/\s+/).map((value) => value === "bold" ? 700 : Number(value));
    !weights.length || weights[0] > 700 || weights.at(-1) < 700 || weights.some(Number.isNaN) || (face.style === "normal" ? boldNormal = true : /^(italic|oblique)\b/.test(face.style) && (boldItalic = true));
  }
  return boldNormal && !boldItalic;
}
var HHEA_LINE_EM = /* @__PURE__ */ new Map([["segoe ui emoji", 2191 / 2048]]);
function createCanvasMeasurer(options = {}) {
  let context, reference, widthCache = /* @__PURE__ */ new Map(), unitWidthCache = /* @__PURE__ */ new Map(), metricCache = /* @__PURE__ */ new Map(), stackCache = /* @__PURE__ */ new Map(), fallback = createFakeMeasurer(), angsanaInstalled, ctx = () => {
    if (context !== void 0) return context;
    try {
      context = typeof document > "u" ? null : document.createElement("canvas").getContext("2d");
    } catch {
      context = null;
    }
    return context;
  }, measure = (c) => reference ??= createReferenceTextMeasurer(c, document), faceName = (font) => font.complexScript ? `${font.family}cs` : font.family, fontStack = (font) => {
    let stackKey = `${faceName(font)}\0${font.fallback ?? ""}`, stack = stackCache.get(stackKey);
    return stack === void 0 && (stack = cssFontStack(font.family, font.fallback, font.complexScript), stackCache.size >= 256 && stackCache.delete(stackCache.keys().next().value), stackCache.set(stackKey, stack)), stack;
  }, fontString = (font, sizePx = font.sizePx) => `${font.italic && (options.drawnWidths || !usesSyntheticItalic(font.family, font.bold, font.italic)) ? "italic " : ""}${font.bold ? "bold " : ""}${sizePx}px ${fontStack(font)}`, metricsOf = (c, font) => {
    let faceKey = `${faceName(font)}\0${font.fallback ?? ""}\0${font.bold ? 1 : 0}${font.italic ? 1 : 0}`, cached = metricCache.get(faceKey);
    if (cached) return cached;
    let key = fontString(font, 2048), prevFont = c.font;
    c.font = key;
    let measured = c.measureText("Mg");
    prevFont && (c.font = prevFont);
    let referencePx = measure(c).referencePx, ascent = measured.fontBoundingBoxAscent ?? referencePx * 0.95, fontBox = ascent + (measured.fontBoundingBoxDescent ?? referencePx * 0.27), span = document.createElement("span");
    span.style.cssText = "position:fixed;visibility:hidden;display:inline-block;padding:0;border:0;margin:0", span.style.font = key, span.style.lineHeight = "normal", span.textContent = "Mg", document.body?.append(span);
    let height;
    try {
      height = span.getBoundingClientRect().height || fontBox;
    } finally {
      span.remove();
    }
    let gap = height - fontBox, above = typoLineGapEm(font.family) > 0 ? gap / 2 : gap, metrics = {
      ascent: (ascent + above) / referencePx,
      height: height / referencePx
    }, word = wordFaceVerticalMetrics(font.family, font.fallback);
    if (word && !word.lineGap) {
      let total = word.ascent + word.descent, off = Math.abs(metrics.height - total), own = wordOwnVerticalMetrics(font.family) !== void 0, hhea = own ? HHEA_LINE_EM.get(font.family.trim().toLowerCase()) : void 0;
      hhea !== void 0 && Math.abs(metrics.height - hhea) < 5e-3 * hhea && (metrics.height = total, metrics.ascent = word.ascent);
      let heightOff = off > 2e-3, descentOff = Math.abs(metrics.height - metrics.ascent - word.descent) > 2e-3;
      off < (own ? 0.03 * total : 5e-3) && (heightOff || descentOff) && (heightOff && own && (metrics.height = total), metrics.ascent = metrics.height - word.descent);
    }
    let eastAsian = wordEastAsianLineMetrics(font.family);
    return eastAsian && (metrics.ascent = eastAsian.ascent, metrics.height = eastAsian.ascent + eastAsian.descent), metricCache.size >= 256 && metricCache.delete(metricCache.keys().next().value), metricCache.set(faceKey, metrics), metrics;
  }, measurer = {
    get handlesGlyphFallback() {
      return ctx() !== null;
    },
    widthOf(text, font) {
      let c = ctx();
      if (!c) return fallback.widthOf(text, font);
      if (font.smallCaps)
        return smallCapsRuns(text, font.sizePx).reduce(
          (sum, run) => sum + measurer.widthOf(run.text, { ...font, sizePx: run.sizePx, smallCaps: false }),
          0
        );
      if (!options.drawnWidths && font.family.trim().toLowerCase() === "angsana new" && (angsanaInstalled ??= isFontFamilyInstalledLocally(font.family), !angsanaInstalled)) {
        let em = angsanaNewWidthEm(text, !!font.bold, !!font.italic);
        if (em !== void 0) return em * font.sizePx;
      }
      if (!options.drawnWidths) {
        let symbolEm = symbolBulletWidthEm(text, font.family);
        if (symbolEm !== void 0) return symbolEm * font.sizePx;
      }
      let kerning = font.kerning ?? "auto", ligatures = font.ligatures ?? "auto";
      if (!options.drawnWidths) {
        let unitKey = `${faceName(font)}\0${font.fallback ?? ""}\0${font.bold ? 1 : 0}${font.italic ? 1 : 0}\0${kerning}\0${ligatures}\0${text}`, perPx = unitWidthCache.get(unitKey);
        if (perPx === void 0) {
          let shaping2 = {
            kerning,
            // Word joins no ligatures unless a run asks for them (w14:ligatures, #444).
            ligatures: font.ligatures === void 0 || font.ligatures === "none" ? "none" : ligatureCss(font.ligatures)
          };
          perPx = measure(c).widthPerPx(text, (sizePx) => fontString(font, sizePx), shaping2), unitWidthCache.size >= 2e4 && unitWidthCache.delete(unitWidthCache.keys().next().value), unitWidthCache.set(unitKey, perPx);
        }
        return perPx * font.sizePx;
      }
      let key = `${faceName(font)}\0${font.fallback ?? ""}\0${font.sizePx}\0${font.bold ? 1 : 0}${font.italic ? 1 : 0}\0${kerning}\0${ligatures}\0${text}`, cached = widthCache.get(key);
      if (cached !== void 0) return cached;
      let shaping = {
        kerning,
        // Word joins no ligatures unless a run asks for them (w14:ligatures, #444).
        ligatures: font.ligatures === void 0 || font.ligatures === "none" ? "none" : ligatureCss(font.ligatures)
      }, width = measure(c).widthAt(text, fontString(font), shaping);
      return widthCache.size >= 2e4 && widthCache.delete(widthCache.keys().next().value), widthCache.set(key, width), width;
    },
    ascentOf(font) {
      let c = ctx();
      return c ? metricsOf(c, font).ascent * font.sizePx : fallback.lineHeightOf(font) * 0.8;
    },
    lineHeightOf(font) {
      let c = ctx();
      return c ? metricsOf(c, font).height * font.sizePx : fallback.lineHeightOf(font);
    }
  };
  return measurer;
}

export { createCanvasMeasurer, usesSyntheticItalic };

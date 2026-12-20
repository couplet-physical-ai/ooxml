import { picturePaint } from './chunk-ETPATENI.js';

// src/picture-view.ts
function pictureNeedsSvg(fill) {
  return !!(fill && (fill.crop || fill.layout?.tile || Object.values(fill.layout?.fillRect ?? {}).some((n) => n !== 0) || fill.effects?.some((effect) => effect.kind !== "unsupported")));
}
function pictureSvg(doc, fill, url, width, height, context = {}) {
  let ns = "http://www.w3.org/2000/svg", svg = doc.createElementNS(ns, "svg");
  svg.setAttribute("width", String(width)), svg.setAttribute("height", String(height)), svg.setAttribute("viewBox", `0 0 ${width} ${height}`), svg.style.width = "100%", svg.style.height = "100%";
  let defs = doc.createElementNS(ns, "defs");
  svg.append(defs);
  let result = picturePaint(doc, defs, fill, url, { width, height, ...context }), rect = doc.createElementNS(ns, "rect");
  return rect.setAttribute("width", String(width)), rect.setAttribute("height", String(height)), rect.setAttribute("fill", result.paint), svg.append(rect), result.unapplied.length && (svg.dataset.unappliedPictureEffects = result.unapplied.join(",")), result.approximated?.length && (svg.dataset.approximatedPictureEffects = result.approximated.join(",")), svg;
}

export { pictureNeedsSvg, pictureSvg };

import { isShapedRun, MAX_TOP_UP, measureFont } from './chunk-LT76KXBQ.js';
import { createReferenceTextMeasurer } from './chunk-NAKEBNZ7.js';
import { isFontFace, keyOf } from './chunk-MZW4NEOO.js';

// src/visio/worker-fonts.ts
var MAX_CHARACTERS = MAX_TOP_UP, MAX_RUN = 256, range = (from, to) => Array.from({ length: to - from + 1 }, (_, index) => String.fromCodePoint(from + index)), REPERTOIRE = [
  ...range(32, 126),
  ...range(160, 383),
  ...range(8208, 8231),
  ...range(8240, 8250),
  "\u20AC",
  "\u2122"
], familyOf = (face) => face.family.trim().replace(/^(["'])(.*)\1$/su, "$2").trim();
function measureFaceAdvances(faces, characters, doc) {
  let families = [
    ...new Set(
      faces.filter((face) => face.status === "loaded" && (doc.fonts?.has(face) ?? false)).map(familyOf).filter((family) => family && !/["\\]/u.test(family))
    )
  ], context = families.length ? doc.createElement("canvas").getContext("2d") : null;
  if (!context) return [];
  let reference = createReferenceTextMeasurer(context), measured = [...new Set(characters)].filter(
    (char) => char >= " " && ([...char].length === 1 || [...char].length <= MAX_RUN && isShapedRun(char))
  ).slice(0, MAX_CHARACTERS), out = [];
  for (let family of families)
    for (let bold of [false, true])
      for (let italic of [false, true]) {
        let widths = {};
        for (let char of measured) {
          let width = reference.widthPerPx(
            char,
            (px) => measureFont(family, bold, italic, void 0, px),
            { kerning: "none" }
          );
          Number.isFinite(width) && (widths[char] = width);
        }
        out.push({ family, bold, italic, widths });
      }
  return out;
}
function topUpAdvances(fonts, needs, doc) {
  if (!doc || !Array.isArray(needs) || needs.length > MAX_TOP_UP) return [];
  let characters = needs.filter((char) => typeof char == "string");
  return measureFaceAdvances(fonts.filter(isFontFace), characters, doc);
}
function workerFonts(fonts, edits, doc) {
  let files = [], faces = [];
  for (let font of fonts)
    font && (isFontFace(font) ? faces.push(font) : keyOf(font) !== null && files.push("data" in font ? { ...font, data: font.data.slice() } : { ...font }));
  let advances = faces.length && doc ? measureFaceAdvances(faces, [...REPERTOIRE, ...JSON.stringify(edits)], doc) : [];
  return files.length || advances.length ? { files, advances } : void 0;
}

export { measureFaceAdvances, topUpAdvances, workerFonts };

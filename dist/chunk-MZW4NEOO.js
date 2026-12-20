// src/fonts/host-font-keys.ts
var UNSAFE = /["\\\n\r;{}<>]/u, UNSAFE_URL = /["'\\\s(){}<>]/u, FONT_DATA_URL = /^data:(?:font|application)\/[a-z0-9+.-]+(?:;charset=[a-z0-9-]+)?;base64,/iu;
function isFontFace(value) {
  return typeof value == "object" && value !== null && typeof value.load == "function" && typeof value.family == "string" && "status" in value;
}
function isFontSourceUrl(src) {
  return typeof src != "string" || !src || UNSAFE_URL.test(src) ? false : src.startsWith("blob:") || FONT_DATA_URL.test(src) || /^https?:\/\/[^\s]+$/iu.test(src);
}
var isHostFontBytes = (font) => !isFontFace(font) && "data" in font && font.data instanceof Uint8Array, isUrl = (font) => !isFontFace(font) && typeof font.src == "string", dataIds = /* @__PURE__ */ new WeakMap(), nextDataId = 0, dataId = (data) => {
  let id = dataIds.get(data);
  return id === void 0 && dataIds.set(data, id = ++nextDataId), id;
}, faceIds = /* @__PURE__ */ new WeakMap(), faceId = (face) => {
  let id = faceIds.get(face);
  return id === void 0 && faceIds.set(face, id = ++nextDataId), id;
}, weightOf = (font) => typeof font.weight == "number" || typeof font.weight == "string" ? String(font.weight) : "400";
function keyOf(font) {
  if (isFontFace(font)) return `face:${faceId(font)}`;
  let family = typeof font.family == "string" ? font.family.trim() : "";
  if (!family || UNSAFE.test(family)) return null;
  if (isHostFontBytes(font))
    return `data:${family.toLowerCase()}|${font.bold ? 1 : 0}|${font.italic ? 1 : 0}|${dataId(font.data)}`;
  if (isUrl(font) && isFontSourceUrl(font.src.trim())) {
    let style = font.style === "italic" ? "italic" : "normal";
    return `url:${family.toLowerCase()}|${weightOf(font)}|${style}|${font.src.trim()}`;
  }
  return null;
}
function sameHostFonts(a, b) {
  if (a === b) return true;
  let keys = (fonts) => (fonts ?? []).flatMap((font) => {
    let key = font ? keyOf(font) : null;
    return key === null ? [] : [key];
  }), left = keys(a), right = keys(b);
  return left.length === right.length && left.every((key, index) => key === right[index]);
}

export { isFontFace, isFontSourceUrl, isHostFontBytes, keyOf, sameHostFonts, weightOf };

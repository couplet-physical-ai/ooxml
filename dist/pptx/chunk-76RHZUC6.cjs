'use strict';

// src/fonts/font-set-events.ts
async function loadFontFace(family, source, descriptors) {
  if (typeof FontFace === "undefined") return null;
  const face = new FontFace(family, source, descriptors);
  await face.load();
  return face;
}
var FONT_SET_CHANGE_EVENT = "ooxml-fontschange";
function onFontSetChange(set, listener) {
  set?.addEventListener?.("loadingdone", listener);
  set?.addEventListener?.(FONT_SET_CHANGE_EVENT, listener);
  return () => {
    set?.removeEventListener?.("loadingdone", listener);
    set?.removeEventListener?.(FONT_SET_CHANGE_EVENT, listener);
  };
}
function announceFontSetChange(set) {
  if (typeof Event === "undefined") return;
  set?.dispatchEvent?.(new Event(FONT_SET_CHANGE_EVENT));
}
var HOST_FONTS_WAIT_MS = 3e3;
function hostFontsSettled(fonts, timeoutMs = HOST_FONTS_WAIT_MS) {
  if (!fonts) return Promise.resolve();
  let timer;
  const timeout = new Promise((resolve) => timer = setTimeout(resolve, timeoutMs));
  const ready = fonts.ready.then(
    () => void 0,
    () => void 0
  );
  return Promise.race([ready, timeout]).finally(() => clearTimeout(timer));
}
var named = /* @__PURE__ */ new Map();
var familyKey = (family) => String(family).trim().replace(/^["']|["']$/g, "").toLowerCase();
function nameHostFonts(owner, fonts) {
  if (fonts?.length) named.set(owner, fonts);
  else named.delete(owner);
}
var isHostFontFamily = (family) => [...named.values()].some(
  (fonts) => fonts.some((font) => !!font && familyKey(font.family) === familyKey(family))
);

exports.FONT_SET_CHANGE_EVENT = FONT_SET_CHANGE_EVENT;
exports.HOST_FONTS_WAIT_MS = HOST_FONTS_WAIT_MS;
exports.announceFontSetChange = announceFontSetChange;
exports.hostFontsSettled = hostFontsSettled;
exports.isHostFontFamily = isHostFontFamily;
exports.loadFontFace = loadFontFace;
exports.nameHostFonts = nameHostFonts;
exports.onFontSetChange = onFontSetChange;

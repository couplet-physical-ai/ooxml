// src/fonts/font-set-events.ts
async function loadFontFace(family, source, descriptors) {
  if (typeof FontFace > "u") return null;
  let face = new FontFace(family, source, descriptors);
  return await face.load(), face;
}
var FONT_SET_CHANGE_EVENT = "ooxml-fontschange";
function onFontSetChange(set, listener) {
  return set?.addEventListener?.("loadingdone", listener), set?.addEventListener?.(FONT_SET_CHANGE_EVENT, listener), () => {
    set?.removeEventListener?.("loadingdone", listener), set?.removeEventListener?.(FONT_SET_CHANGE_EVENT, listener);
  };
}
function announceFontSetChange(set) {
  typeof Event > "u" || set?.dispatchEvent?.(new Event(FONT_SET_CHANGE_EVENT));
}
var HOST_FONTS_WAIT_MS = 3e3;
function hostFontsSettled(fonts, timeoutMs = HOST_FONTS_WAIT_MS) {
  if (!fonts) return Promise.resolve();
  let timer, timeout = new Promise((resolve) => timer = setTimeout(resolve, timeoutMs)), ready = fonts.ready.then(
    () => {
    },
    () => {
    }
  );
  return Promise.race([ready, timeout]).finally(() => clearTimeout(timer));
}
var named = /* @__PURE__ */ new Map(), familyKey = (family) => String(family).trim().replace(/^["']|["']$/g, "").toLowerCase();
function nameHostFonts(owner, fonts) {
  fonts?.length ? named.set(owner, fonts) : named.delete(owner);
}
var isHostFontFamily = (family) => [...named.values()].some(
  (fonts) => fonts.some((font) => !!font && familyKey(font.family) === familyKey(family))
);

export { FONT_SET_CHANGE_EVENT, HOST_FONTS_WAIT_MS, announceFontSetChange, hostFontsSettled, isHostFontFamily, loadFontFace, nameHostFonts, onFontSetChange };

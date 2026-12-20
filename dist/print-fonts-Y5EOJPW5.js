import { registerFrameFonts } from './chunk-45LPMYSF.js';
import './chunk-XI5HL4OA.js';
import './chunk-XGNGEFUC.js';
import { isFontFace, isHostFontBytes, isFontSourceUrl } from './chunk-MZW4NEOO.js';
import { encodeBase64 } from 'ooxml-core/digest';

var UNSAFE = /["\\\n\r;{}<>]/u, FORMATS = /* @__PURE__ */ new Set(["truetype", "opentype", "woff", "woff2"]);
function formatOf(data) {
  let tag = String.fromCharCode(...data.subarray(0, 4));
  return tag === "wOF2" ? { format: "woff2", mime: "font/woff2" } : tag === "wOFF" ? { format: "woff", mime: "font/woff" } : tag === "OTTO" ? { format: "opentype", mime: "font/otf" } : { format: "truetype", mime: "font/ttf" };
}
var encoded = /* @__PURE__ */ new WeakMap();
function base64Of(data) {
  let text = encoded.get(data);
  return text === void 0 && encoded.set(data, text = encodeBase64(data)), text;
}
function hostFontFaceRule(font) {
  if (isFontFace(font)) return "";
  let family = typeof font.family == "string" ? font.family.trim() : "";
  if (!family || UNSAFE.test(family)) return "";
  let src, weight, style;
  if (isHostFontBytes(font)) {
    if (!font.data.length) return "";
    let { format, mime } = formatOf(font.data);
    src = `url("data:${mime};base64,${base64Of(font.data)}") format("${format}")`, weight = font.bold ? "700" : "400", style = font.italic ? "italic" : "normal";
  } else {
    let url = font.src.trim();
    if (!isFontSourceUrl(url)) return "";
    let format = font.format && FORMATS.has(font.format) ? ` format("${font.format}")` : "";
    if (src = `url("${url}")${format}`, weight = typeof font.weight == "number" || typeof font.weight == "string" ? String(font.weight) : "400", !/^[a-z0-9 ]+$/iu.test(weight)) return "";
    style = font.style === "italic" ? "italic" : "normal";
  }
  return `@font-face {
	font-family: "${family}";
	src: ${src};
	font-weight: ${weight};
	font-style: ${style};
	font-display: swap;
}`;
}
function hostFontFaceRules(fonts) {
  return [...new Set((fonts ?? []).map(hostFontFaceRule).filter(Boolean))];
}
function hostFontFaceCss(fonts) {
  return hostFontFaceRules(fonts).join(`
`);
}

// src/xlsx/print-fonts.ts
var PRINT_FONT_WAIT_MS = 3e3;
function printFontCss(fonts) {
  return hostFontFaceCss(fonts);
}
function withPrintFonts(html, fonts) {
  let css = printFontCss(fonts);
  if (!css) return html;
  let at = html.indexOf("</head>"), style = `<style data-xve-host-fonts>
${css}
</style>`;
  return at < 0 ? `${style}${html}` : `${html.slice(0, at)}${style}${html.slice(at)}`;
}
function printFontsLoaded(doc, fonts = []) {
  let set = doc.fonts, shared = registerFrameFonts(doc, fonts.filter(isFontFace));
  if (!set || !shared && !doc.querySelector("style[data-xve-host-fonts]"))
    return Promise.resolve();
  let loads = [...set].map(
    (face) => face.load().then(
      () => {
      },
      () => {
      }
    )
  );
  return new Promise((resolve) => {
    let timer = setTimeout(resolve, PRINT_FONT_WAIT_MS);
    Promise.all([...loads, shared?.ready]).then(() => {
      clearTimeout(timer), resolve();
    });
  });
}
function printWithFonts(html, fonts) {
  return [withPrintFonts(html, fonts), (doc) => printFontsLoaded(doc, fonts)];
}
function previewFonts(frame, html, fonts) {
  let printed = printWithFonts(html, fonts), share = () => {
    frame.contentDocument && printed[1](frame.contentDocument);
  };
  return frame.addEventListener("load", share), printed[0] === html ? share() : frame.srcdoc = printed[0], printed;
}

export { PRINT_FONT_WAIT_MS, previewFonts, printFontCss, printFontsLoaded, printWithFonts, withPrintFonts };
